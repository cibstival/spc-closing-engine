
""
import os, re, sys, io, zipfile, glob, datetime as dt, difflib, itertools, copy, json, time
from decimal import Decimal
import xml.etree.ElementTree as ET
import openpyxl

CELL_TAGS = {"TD", "TH", "TU", "TE"}
STATEMENT_SHEETS = ("BS", "IS", "CF", "자변", "RE")
NOTE_SHEETS = ("주석", "세무조정")

def load_dsd(path):
    with zipfile.ZipFile(path) as z:
        entries = {n: z.read(n) for n in z.namelist()}
    root = ET.fromstring(entries["contents.xml"])
    return entries, root

class _RawNameInfo(zipfile.ZipInfo):
    ""
    def _encodeFilenameFlags(self):
        try:
            return self.filename.encode("ascii"), self.flag_bits
        except UnicodeEncodeError:
            try:
                return self.filename.encode("cp437"), self.flag_bits & ~0x800
            except UnicodeEncodeError:
                return self.filename.encode("cp949"), self.flag_bits & ~0x800

def _fix_adelim_row(tes):
    ""
    n = 0
    for j in range(1, len(tes)):
        v = [int(t.get("ADELIM")) for t in tes]
        if v[j] not in v[:j]:
            continue
        lo = v[j - 1] if j > 0 else -1
        hi = v[j + 1] if j + 1 < len(v) else 99
        free = [k for k in range(lo + 1, hi) if k not in v]
        if free:
            tes[j].set("ADELIM", str(free[0])); n += 1
            continue
        lo2 = v[j - 2] if j >= 2 else -1
        free = [k for k in range(lo2 + 1, v[j - 1]) if k not in v]
        if free:
            tes[j - 1].set("ADELIM", str(free[-1])); n += 1
    return n

def dsd_open_guard(root):
    ""
    if os.environ.get("SPC_SAVE_GUARD", "1") == "0":
        return
    for tb in root.iter("TABLE"):
        th = tb.find("THEAD")
        bd = tb.find("TBODY")
        if th is not None:
            data = [tr for tr in th if any(c.tag in ("TE", "TD") for c in tr)]
            if data:
                if bd is None:
                    bd = ET.Element("TBODY")
                    tb.insert(list(tb).index(th) + 1, bd)
                for j, tr in enumerate(data):
                    th.remove(tr)
                    bd.insert(j, tr)
        if bd is not None and len(bd) == 0:
            cg = tb.find("COLGROUP")
            n = len(cg) if cg is not None and len(cg) else 1
            tr = ET.SubElement(bd, "TR")
            for _ in range(n):
                ET.SubElement(tr, "TD").text = "-"
    for tr in root.iter("TR"):
        tes = [c for c in tr if c.tag == "TE" and (c.get("ADELIM") or "").isdigit()]
        if len(tes) != len({c.get("ADELIM") for c in tes}):
            _fix_adelim_row(tes)
    for tu in root.iter("TU"):
        if re.fullmatch(r"PERIOD(FROM|TO)2?", tu.get("AUNIT") or ""):
            d = re.findall(r"\d+", "".join(tu.itertext()))
            if len(d) >= 3 and len(d[0]) == 4:
                tu.set("AUNITVALUE", d[0] + d[1].zfill(2) + d[2].zfill(2))

def save_dsd(entries, root, path):
    dsd_open_guard(root)
    buf = io.BytesIO()
    ET.ElementTree(root).write(buf, encoding="utf-8", xml_declaration=True, short_empty_elements=False)
    entries = dict(entries)
    entries["contents.xml"] = buf.getvalue()
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for n, b in entries.items():
            zi = _RawNameInfo(n, date_time=time.localtime()[:6])
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.create_system = 0
            zi.external_attr = 0x81B40020
            z.writestr(zi, b)

def D(x):
    return Decimal(str(x)) if isinstance(x, (int, float)) and not isinstance(x, bool) else Decimal(0)

def cells(tr):
    return [c for c in tr if c.tag in CELL_TAGS]

def text(e):
    return re.sub(r"\s+", " ", "".join(e.itertext())).strip()

def parse_num(s):
    s = (s or "").replace("&cr;", "").strip()
    if s in ("-", "－", "–"):
        return Decimal(0)
    m = re.fullmatch(r"\(?\s*-?[\d,]+(\.\d+)?\s*\)?", s)
    if not m:
        return None
    neg = s.startswith("(") or s.startswith("-")
    v = Decimal(re.sub(r"[^\d.]", "", s))
    return -v if neg else v

def equity_stale_rows(root, tables=None):
    ""
    out = []
    if os.environ.get("SPC_EQ_STALE", "1") == "0":
        return out
    nz = lambda x: re.sub(r"[\s\xa0]|&cr;", "", x or "")
    par = None
    for t in list(tables if tables is not None else root.iter("TABLE")):
        trs = [tr for tr in t.iter("TR") if cells(tr)]
        if len(trs) < 6:
            continue
        h = [nz(text(c)) for c in cells(trs[0])]
        if not h or h[-1] not in ("총계", "합계") or "자본금" not in h:
            continue
        rows = [(tr, nz(text(cells(tr)[0])), cells(tr)) for tr in trs[1:] if len(cells(tr)) == len(h)]
        val = lambda cs: [parse_num(text(c)) or 0 for c in cs[1:]]
        day = [k for k, (tr, lab, cs) in enumerate(rows) if re.match(r"^[ⅠⅡⅢⅣⅤⅥIV]+\.\d{4}\.\d{1,2}\.\d{1,2}", lab)]
        seen = set()
        for a, b in zip(day, day[1:]):
            if "초" not in rows[a][1] or "말" not in rows[b][1]:
                continue
            mv = [k for k in range(a + 1, b) if re.match(r"^\d+\.", rows[k][1])]
            op, cl = val(rows[a][2]), val(rows[b][2])
            tot = [sum(val(rows[k][2])[j] for k in mv) for j in range(len(op))]
            gap = [op[j] + tot[j] - cl[j] for j in range(len(op))]
            name = lambda k: re.sub(r"^\d+\.", "", rows[k][1])
            if any(abs(g) > 1 for g in gap):
                hit = [k for k in mv if (name(k), tuple(val(rows[k][2]))) in seen and any(val(rows[k][2]))
                       and all(abs(gap[j] - val(rows[k][2])[j]) <= 1 for j in range(len(op)))]
                if len(hit) == 1 and len(mv) > 1:
                    if par is None:
                        par = {c: p for p in root.iter() for c in p}
                    k0 = hit[0]
                    out.append((text(rows[k0][2][0]).strip(), text(rows[k0][2][-1]).strip()))
                    par[rows[k0][0]].remove(rows[k0][0])
                    for q, k in enumerate([k for k in mv if k != k0], 1):
                        for e in rows[k][2][0].iter():
                            if e.text and re.match(r"^\s*\d+\.", e.text):
                                e.text = re.sub(r"^(\s*)\d+\.", lambda m_: f"{m_.group(1)}{q}.", e.text)
                                break
            seen |= {(name(k), tuple(val(rows[k][2]))) for k in mv}
    return out

def fmt_num(v):
    v = int(Decimal(v).quantize(Decimal(1)))
    if v == 0:
        return "-"
    return f"({abs(v):,})" if v < 0 else f"{v:,}"

def fmt_dec(v, ref):
    ""
    m = re.match(r"^\(?-?[\d,]+\.(\d{1,4})\)?$", (ref or "").strip())
    if not m or os.environ.get("SPC_DEC_LIKE", "1") == "0":
        return fmt_num(v)
    k = len(m.group(1))
    x = Decimal(v).quantize(Decimal(1).scaleb(-k), rounding="ROUND_HALF_UP")
    if x == 0:
        return "-"
    return f"({abs(x):,.{k}f})" if x < 0 else f"{x:,.{k}f}"

def set_cell(cell, value):
    ""
    kids = list(cell)
    if not kids:
        cell.text = value
        return True
    if len(kids) == 1 and kids[0].tag == "SPAN" and not list(kids[0]):
        cell.text = None
        kids[0].text = value
        return True
    return False

DELTA = re.compile(r"[가-힣]\s*(감소\s*\(\s*증가\s*\)|증가\s*\(\s*감소\s*\))")

_NI_SYN = os.environ.get("SPC_NI_SYN", "1") != "0"

def norm_label(s):
    s = re.sub(r"\(주\s*석?[\d,\s]*\)|\(주\d+\)", "", str(s or ""))
    s = re.sub(r"^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.|^(?:IX|IV|V?I{1,3}|V|X)\.|^\d+\.|^[가-하]\.", "", s.strip())
    if os.environ.get("SPC_LABEL_PAREN_NUM", "1") != "0":
        s = re.sub(r"^\s*(?:\(\s*\d+\s*\)|\d+\)|\(\s*[가나다라마바사아자차카타파하]\s*\)|[가나다라마바사아자차카타파하]\))\s*", "", s)
    s = re.sub(r"[\s·,\.\(\)&;]|cr", "", s)
    return s

def sim(a, b):
    a, b = norm_label(a), norm_label(b)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    if a in b or b in a:
        return 0.85
    return difflib.SequenceMatcher(None, a, b).ratio()

def grid(table):
    ""
    occupied = {}
    out = []
    for r, tr in enumerate(table.iter("TR")):
        row, c = [], 0
        for cell in cells(tr):
            while occupied.get((r, c)):
                c += 1
            cs = int(cell.attrib.get("COLSPAN", "1") or 1)
            rs = int(cell.attrib.get("ROWSPAN", "1") or 1)
            for dr in range(rs):
                for dc in range(cs):
                    occupied[(r + dr, c + dc)] = True
            row.append((cell, c, c + cs - 1))
            c += cs
        out.append((tr, row))
    return out

CUR = re.compile(r"\(당\)|당\s*기|당기말|당반기|당분기" + (r"|당\s*\d\s*(분기|반기)" if os.environ.get("SPC_HEAD_NUMQ", "1") != "0" else ""))
PRE = re.compile(r"\(전\)|전\s*기|전기말|전반기|전분기" + (r"|전\s*\d\s*(분기|반기)" if os.environ.get("SPC_HEAD_NUMQ", "1") != "0" else ""))

def period_columns(g):
    ""
    for tr, row in g[:3]:
        cur = [(a, b) for cell, a, b in row if CUR.search(text(cell)) and not PRE.search(text(cell))]
        pre = [(a, b) for cell, a, b in row if PRE.search(text(cell)) and not CUR.search(text(cell))]
        if cur and pre:
            return cur[0], pre[0]
    for tr, row in g[:3]:
        pat_ = r"\s*제\s*(\d+)\s*기\s*" if os.environ.get("SPC_HEAD_KISU", "1") == "0" else r"\s*제\s*(\d+)\s*기(?:\s*(?:반기|분기|\d\s*분기)?\s*(?:말)?|\s*기말)?(?:\s*[\"“&].*)?\s*"

        ks = [(int(m.group(1)), a, b) for cell, a, b in row for m in [re.fullmatch(pat_, text(cell))] if m]
        if len(ks) == 2 and ks[0][0] == ks[1][0] + 1:
            return (ks[0][1], ks[0][2]), (ks[1][1], ks[1][2])
    return None

def is_won(p):
    ""
    if p.get("kblk"):
        return False
    return p["sheet"] in STATEMENT_SHEETS or p.get("won", False)

def _comp_end(ce, g):
    ""
    m = 12
    try:
        if os.environ.get("SPC_FY6_COMP", "1") == "1" and 150 <= (g["전기말"] - g["전기초"]).days <= 200:
            m = 6
    except Exception:
        pass
    y, mo = ce.year, ce.month - m
    while mo <= 0:
        y, mo = y - 1, mo + 12
    import calendar
    last = calendar.monthrange(y, mo)[1]
    return dt.date(y, mo, last if ce.day >= 28 else min(ce.day, last))

class Pool:
    ""

    def __init__(self, a_path):
        self.wb = openpyxl.load_workbook(a_path, data_only=True)
        self.path = a_path
        self.pairs = []
        for sh in STATEMENT_SHEETS + NOTE_SHEETS:
            if sh in self.wb.sheetnames:
                self._scan(self.wb[sh])
        self.info = self._general()
        self._mark_won_twins()
        self._mark_stmt_kblocks()
        self.q3 = []
        if "IS_3개월" in self.wb.sheetnames:
            ws = self.wb["IS_3개월"]
            for r in range(2, ws.max_row + 1):
                if ws.cell(r, 2).value is not None and isinstance(ws.cell(r, 4).value, (int, float)):
                    self.q3.append(dict(code=ws.cell(r, 1).value, label=str(ws.cell(r, 2).value), cur=D(ws.cell(r, 4).value)))
        elif "IS" in self.wb.sheetnames and os.environ.get("SPC_WP_Q3", "1") != "0":

            ws = self.wb["IS"]
            hdr = None
            for r in range(1, min(ws.max_row, 12) + 1):
                for c in (12, 13):
                    v = ws.cell(r, c).value
                    if isinstance(v, str) and re.search(r"직전\s*\d+\s*개월|이번\s*3\s*개월", v):
                        hdr = r
                if hdr:
                    break
            if hdr:
                for r in range(hdr + 1, ws.max_row + 1):
                    k, m = ws.cell(r, 11).value, ws.cell(r, 13).value
                    if isinstance(k, str) and k.strip() and isinstance(m, (int, float)):
                        self.q3.append(dict(code=None, label=k.strip(), cur=D(m)))

    def _row_label(self, ws, r, upto):
        parts = [str(ws.cell(r, c).value) for c in range(1, upto)
                 if isinstance(ws.cell(r, c).value, str) and ws.cell(r, c).value.strip()]
        return " ".join(parts)

    def _parts(self, ws, r, upto):
        return [str(ws.cell(r, c).value).strip() for c in range(2, upto)
                if isinstance(ws.cell(r, c).value, str) and ws.cell(r, c).value.strip()]

    def _scan(self, ws):
        sh = ws.title
        if sh == "자변":
            self._scan_equity(ws)
            return
        maxc = min(ws.max_column, 14)
        hdr = None
        won = False
        for r in range(1, ws.max_row + 1):
            vals = [ws.cell(r, c).value for c in range(1, maxc + 1)]
            u = next((v for v in vals if isinstance(v, str) and "단위" in v and len(v) < 20), None)
            if u:
                won = "천원" not in u and "원" in u
            cur = [c + 1 for c, v in enumerate(vals) if isinstance(v, str) and CUR.search(v) and not PRE.search(v)]
            pre = [c + 1 for c, v in enumerate(vals) if isinstance(v, str) and PRE.search(v) and not CUR.search(v)]
            if cur and not pre and hdr is None and sh in STATEMENT_SHEETS and os.environ.get("SPC_POOL_SINGLE", "1") != "0" \
                    and not any(isinstance(v, str) and PRE.search(v) and not CUR.search(v)
                                for rr in ws.iter_rows(min_row=r, max_row=min(ws.max_row, r + 3), max_col=maxc, values_only=True) for v in rr):

                cols_ = []
                for c in range(cur[0], maxc + 1):
                    if any(isinstance(ws.cell(rr, c).value, (int, float)) and not isinstance(ws.cell(rr, c).value, bool)
                           for rr in range(r + 1, min(ws.max_row, r + 30) + 1)):
                        cols_.append(c)
                    elif cols_:
                        break
                if cols_ and len(cols_) <= 4:
                    hdr = (cols_, [], r)
                    continue
            if cur and pre:
                cur_end = pre[0] - 1
                if os.environ.get("SPC_CUR_END_HDR", "1") != "0" and cur[0] < pre[0]:

                    mid_ = [c for c in range(cur[0] + 1, pre[0]) if isinstance(vals[c - 1], str) and vals[c - 1].strip() and c not in cur]
                    if mid_:
                        cur_end = mid_[0] - 1
                nxt = [c for c in range(pre[0] + 1, maxc + 1)
                       if isinstance(vals[c - 1], str) and vals[c - 1].strip() and c not in cur + pre]
                pre_end = (nxt[0] - 1) if nxt else maxc

                cc_, pc_ = list(range(cur[0], cur_end + 1)), list(range(pre[0], pre_end + 1))
                if os.environ.get("SPC_POOL_TRIM_EMPTY", "1") != "0" and sh in STATEMENT_SHEETS:

                    num_ = lambda c: any(isinstance(ws.cell(rr, c).value, (int, float)) and not isinstance(ws.cell(rr, c).value, bool)
                                         for rr in range(r + 1, min(ws.max_row, r + 60) + 1))
                    cct, pct = [c for c in cc_ if num_(c)], [c for c in pc_ if num_(c)]
                    if cct and pct and len(cct) == len(pct) and (cct != cc_[:len(cct)] or pct != pc_[:len(pct)]):
                        cc_, pc_ = cct, pct
                hdr = (cc_, pc_, r)
                continue
            if hdr is None:
                continue
            cc, pc, hr = hdr
            first_num = min(cc + pc)
            if not pc:
                label = self._row_label(ws, r, first_num)
                if not label and not any(isinstance(ws.cell(r, c).value, (int, float)) for c in cc):
                    continue
                for i, c in enumerate(cc):
                    cv = ws.cell(r, c).value
                    if isinstance(cv, (int, float)) and not isinstance(cv, bool):
                        self.pairs.append(dict(sheet=sh, row=r, col=i, label=label, code=None, prev=D(None), cur=D(cv), sec=hr,
                                               parts=self._parts(ws, r, first_num), won=False, hidden=bool(ws.row_dimensions[r].hidden)))
                continue
            label = self._row_label(ws, r, first_num)
            if not label and not any(isinstance(ws.cell(r, c).value, (int, float)) for c in cc + pc):
                continue
            code = ws.cell(r, 1).value if isinstance(ws.cell(r, 1).value, int) else None
            for i, c in enumerate(cc):
                if i >= len(pc):
                    break
                cv, pv = ws.cell(r, c).value, ws.cell(r, pc[i]).value
                if isinstance(cv, (int, float)) or isinstance(pv, (int, float)):
                    self.pairs.append(dict(sheet=sh, row=r, col=i, label=label, code=code,
                                           prev=D(pv), cur=D(cv), sec=hr, parts=self._parts(ws, r, first_num),
                                           won=won and sh in NOTE_SHEETS,
                                           hidden=bool(ws.row_dimensions[r].hidden)))

    def _scan_equity(self, ws):
        ""
        rows = [r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str)]
        blocks, cur = [], None
        for r in rows:
            t = ws.cell(r, 1).value.strip()
            if re.match(r"^[ⅠⅣ]\.", t):
                cur = []
                blocks.append(cur)
            if cur is not None:
                cur.append(r)
        if len(blocks) < 2:
            return
        bp, bc = blocks[0], blocks[1]
        if len(blocks) > 2 and os.environ.get("SPC_EQ_ASCII", "1") != "0":
            iv = next((j for j, b in enumerate(blocks) if re.match(r"^Ⅳ\.", str(ws.cell(b[0], 1).value).strip())), None)
            if iv:
                bp, bc = blocks[iv - 1], blocks[iv]
        pairs_ = list(itertools.zip_longest(bp, bc)) if os.environ.get("SPC_EQ_ASCII", "1") != "0" else list(zip(bp, bc))
        for rp, rc in pairs_:
            if rc is None:
                continue
            for c in range(3, 9):
                pv, cv = (ws.cell(rp, c).value if rp is not None else None), ws.cell(rc, c).value
                if isinstance(pv, (int, float)) or isinstance(cv, (int, float)):
                    self.pairs.append(dict(sheet="자변", row=rc, col=c, label=ws.cell(rc, 1).value, code=None,
                                           prev=D(pv), cur=D(cv), hidden=False))

    def _general(self):
        ws = self.wb["일반사항"]
        g = {}
        for r in range(1, 40):
            k = ws.cell(r, 1).value
            if not isinstance(k, str):
                continue
            k = k.strip()
            if k in ("전기 기수", "당기 기수"):
                v_ = ws.cell(r, 2).value
                try:
                    g[k] = int(float(str(v_).replace("기", "").strip()))
                except (TypeError, ValueError):
                    pass
            if k in ("전기초", "전기말", "당기초", "당기말", "전기처분일", "당기처분일"):
                y, m, d = (ws.cell(r, c).value for c in (2, 3, 4))
                if all(isinstance(x, (int, float)) for x in (y, m, d)):
                    g[k] = dt.date(int(y), int(m), int(d))
        g["회사명"] = ws.cell(3, 5).value or ws.cell(2, 5).value
        return g

    def _mark_stmt_kblocks(self):
        ""
        for sh in STATEMENT_SHEETS:
            ps = sorted([p for p in self.pairs if p["sheet"] == sh], key=lambda p: p["row"])
            ni = [p for p in ps if re.search(r"당기순(이익|손익|손실)", norm_label(p["label"])) and p["cur"]]
            if len(ni) < 2:
                continue
            main = ni[0]
            stop = min((x["row"] for x in ni[1:] if abs(abs(x["cur"]) - abs(main["cur"])) < 1), default=10 ** 9)
            for q in ni[1:]:
                if abs(abs(q["cur"]) * 1000 - abs(main["cur"])) <= 1000 and abs(main["cur"]) >= 100000:
                    lo = max((p["row"] for p in ps if p["row"] < q["row"] and p is not main and p["row"] <= main["row"]), default=main["row"])
                    for p in self.pairs:
                        if p["sheet"] == sh and main["row"] < p["row"] < stop and abs(p["row"] - q["row"]) <= 12:
                            p["kblk"] = True

    def _mark_won_twins(self):
        ""
        from collections import defaultdict
        by = defaultdict(list)
        for p in self.pairs:
            if p["sheet"] not in STATEMENT_SHEETS and not p.get("won"):
                by[(p["sheet"], norm_label(p["label"]), p.get("col"))].append(p)
        for ps in by.values():
            if len(ps) < 2:
                continue
            for a in ps:
                for b in ps:
                    if a is b:
                        continue
                    va, vb = [x for x in (a["cur"], a["prev"]) if x], [x for x in (b["cur"], b["prev"]) if x]
                    if va and len(va) == len(vb) and all(abs(x - y * 1000) <= 1000 for x, y in zip(va, vb)):
                        a["won"] = True

    def find(self, v, label, unit, prefer):
        ""
        out = []
        for p in self.pairs:
            pv = p["prev"] if unit == 1 else (p["prev"] / 1000 if is_won(p) else p["prev"])
            pv_r = pv.quantize(Decimal(1)) if unit != 1 else pv
            if unit != 1 and is_won(p):
                pv_r = (p["prev"] / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP")
            for sgn in (1, -1):
                if pv_r * sgn == v and (v != 0):
                    s = sim(label, p["label"]) + (0.3 if p["sheet"] in prefer else 0) - (0.05 if sgn < 0 else 0)
                    out.append((s, sgn, p))
        out.sort(key=lambda x: -x[0])
        return out

    def cur_of(self, p, unit, sgn=1):
        if unit == 1 or not is_won(p):
            return p["cur"] * sgn
        return (p["cur"] / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP") * sgn

def table_unit(tables, i):
    ""
    tr0 = next(tables[i].iter("TR"), None)
    if tr0 is not None:
        t0 = text(tr0)
        if "단위" in t0 and len(t0) < 40:
            return 1000 if "천원" in t0 else 1
    for j in (i - 1, i - 2):
        if j >= 0:
            t = text(tables[j])
            if "단위" in t and len(t) < 40:
                return 1000 if "천원" in t else 1
    return 1

def row_label(row, upto_col):
    return " ".join(text(c) for c, a, b in row if b < upto_col and text(c) and parse_num(text(c)) is None)

EQ_HEAD = re.compile(r"^[ⅠⅣ]\.|^(?:I|IV)\.\s|^\d{4}\.\d{2}\.\d{2}\s*\((전|당)기초\)") if os.environ.get("SPC_EQ_ASCII", "1") != "0" \
    else re.compile(r"^[ⅠⅣ]\.|^\d{4}\.\d{2}\.\d{2}\s*\((전|당)기초\)")

def eq_norm(s):
    ""
    s = re.sub(r"\d{4}\.\d{2}\.\d{2}", "", str(s))
    s = re.sub(r"(반기|분기|당기)순(이익|손실|손익)(\(손실\))?", "당기순손익", s)
    return re.sub(r"(당|전)(반기|분기)말", r"\1기말", s)

PIT = re.compile(r"말|현재")
ROMAN_HEAD = re.compile(r"^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+|IX|IV|V?I{1,3}|V|X)\s*\.")
GENERIC = re.compile(r"^(합\s*계|소\s*계|계|총\s*계)$")
TOC_ROW = re.compile(r"(?:\s-){4,}\s*$|(?:-\s){4,}")

SUMMARY_HDR = re.compile(r"^제\s*\d+\s*기$")

def annual_pc(ga):
    ""
    pc = period_columns(ga)
    if pc:
        return pc, False
    for tr, row in ga[:3]:
        cur = [(a, b) for c, a, b in row if CUR.search(text(c)) and not PRE.search(text(c))]
        if cur:
            return (cur[0], cur[0]), True
    for tr, row in ga[:3]:
        cols = [(a, b) for c, a, b in row if SUMMARY_HDR.match(re.sub(r"\s+", " ", text(c)).strip())]
        if len(cols) >= 2:
            return (cols[0], cols[1]), True
    return None, False

def first_body_row(g):
    ""
    for k, (tr, row) in enumerate(g):
        if any(c.tag != "TH" and parse_num(text(c)) is not None for c, a, b in row):
            return k
    return len(g)

def label_set(g):
    return {lab_key(row_label(row, 1)) for tr, row in g[first_body_row(g):]} - {""}

def lab_key(s):
    ""
    s = re.sub(r"(반기|분기)(순|말|중)", r"당기\2", re.sub(r"(당|전)(반기|분기)", r"\1기", str(s)))
    return re.sub(r"\*\d*", "", norm_label(s))

def lead_text(parent_of, t):
    ""
    p = parent_of.get(t)
    if p is None:
        return ""
    kids = list(p)
    k = kids.index(t)
    for x in reversed(kids[max(0, k - 3):k]):
        if x.tag == "TABLE" and os.environ.get("SPC_LEAD_UNIT_TABLE", "1") != "0":
            ux = re.sub(r"&cr;|\s+", " ", text(x)).strip()
            if len(ux) < 60 and "단위" in ux:
                ux = re.sub(r"\(\s*단위[^)]*\)", "", ux).strip()
                if ux:
                    return ux
                continue
        if x.tag != "TABLE" and text(x).strip():
            return re.sub(r"&cr;|\s+", " ", text(x)).strip()
    return ""

PRIOR_LEAD = re.compile(r"전기말\s*$|<\s*전\s*기\s*(말)?\s*>\s*$" if os.environ.get("SPC_PRIOR_LEAD_ANGLE", "1") != "0" else r"전기말\s*$")
CUR_LEAD = re.compile(r"당(반기|분기)?기?말\s*$|<\s*당\s*기\s*(말)?\s*>\s*$" if os.environ.get("SPC_PRIOR_LEAD_ANGLE", "1") != "0" else r"당(반기|분기)?기?말\s*$")

class Gen:
    def __init__(self, prior_dsd, a_path, report_date=None, prior_bs=None, sibling=False):
        self.entries, self.root = load_dsd(prior_dsd)
        self.prior_path = prior_dsd
        self.sibling = sibling
        self.annual = load_dsd(prior_bs)[1] if prior_bs else None
        self.amap = {}
        self.prev_ann = {}
        self.frozen = set()
        self.pit_a = set()
        self.pit_key = set()
        self.pool = Pool(a_path)
        self.report_date = report_date
        self.issues = []
        self.consumed = set()
        self.won = {}
        self.cur_unit = 1
        self.table_src = {}
        self.cur_table = None
        self.stats = dict(shift=0, traced=0, sum_traced=0, label_traced=0, unresolved=0, inserted=0)

    def trace(self, v, label, unit, prefer, section_pairs=None):
        self.last_won = None
        self.last_pair = None
        if v is None:
            return None, "빈칸"
        if DELTA.search(label):
            dv = self.delta_rule(label, unit)
            if dv is not None:
                self.last_won = self.delta_won if unit != 1 else None
                self.stats["traced"] += 1
                return dv, "증감 규칙"
        hint = getattr(self, "row_hint", None)
        nxt = None
        if hint:
            nxt = next((p for p in self.pool.pairs if p["sheet"] == hint[0] and p["row"] == hint[1] and p["col"] == hint[2] + 1), None)
        if v == 0 and nxt is not None and nxt["prev"] == 0:
            self.row_hint = (nxt["sheet"], nxt["row"], nxt["col"])
            sg = -1 if nxt["cur"] > 0 and re.search(r"충당금|할인차금", getattr(self, "col_head", "")) else 1
            self.last_pair = (nxt, sg)
            self.stats["traced"] += 1
            if unit != 1 and is_won(nxt):
                self.last_won = nxt["cur"] * sg
            return self.pool.cur_of(nxt, unit, sg), f"같은 행 {nxt['sheet']}!{nxt['row']}"
        if v == 0:
            syn_ = (lambda x: re.sub(r"유동화대출채권의?이자수익", "유동화자산이자수익", str(x))) \
                if os.environ.get("SPC_DASH_SYN", "1") != "0" else (lambda x: x)
            best = max(((sim(syn_(label), syn_(p["label"])), p) for p in self.pool.pairs
                        if p["sheet"] in prefer and p["col"] == 0), key=lambda x: x[0], default=(0, None))
            if best[0] >= 0.99:
                self.consumed.add((best[1]["sheet"], best[1]["row"]))
                self.stats["label_traced"] += 1
                if unit != 1 and is_won(best[1]):
                    self.last_won = best[1]["cur"]
                return self.pool.cur_of(best[1], unit), f"이름 {best[1]['sheet']}!{best[1]['row']}"
            if unit != 1:
                st = max(((sim(label, p["label"]), p) for p in self.pool.pairs
                          if p["sheet"] in ("BS", "IS") and p["col"] == 0 and p["cur"]), key=lambda x: x[0], default=(0, None))
                if st[0] >= 0.99:
                    self.stats["label_traced"] += 1
                    self.last_won = st[1]["cur"]
                    self.last_pair = (st[1], 1)
                    return self.pool.cur_of(st[1], unit), f"이름 {st[1]['sheet']}!{st[1]['row']}(재무제표)"
            return Decimal(0), "직전 0 유지"
        c = [x for x in self.pool.find(v, label, unit, prefer) if x[2]["sheet"] in prefer]
        if not c and not self._sum_ok(v, unit, prefer):
            c = self.pool.find(v, label, unit, prefer)
        PLW = re.compile(r"상각비|환입|비용|수익|손실|이익")
        if PLW.search(label):
            c = [x for x in c if not (re.search(r"충당금|할인발행차금|할인차금", x[2]["label"])
                                       and not PLW.search(x[2]["label"]))]
            if self.annual is not None and re.search(r"상각비|환입", label):
                c = [x for x in c if sim(label, x[2]["label"]) >= 0.3]
                if not c:
                    lb = re.sub(r"^\s*([0-9]+|[가-하])\.\s*", "", label)
                    st = max(((sim(lb, p["label"]), p) for p in self.pool.pairs if p["sheet"] == "IS" and p["col"] == 0),
                             key=lambda x: x[0], default=(0, None))
                    if st[0] >= 0.9:
                        self.stats["label_traced"] += 1
                        self.last_pair = (st[1], 1)
                        return self.pool.cur_of(st[1], unit), f"이름 IS!{st[1]['row']}(값 대신)"
        if c and "CF" in prefer and os.environ.get("SPC_CF_NAME_FIRST", "1") != "0":

            syn2 = lambda x: re.sub(r"유동화대출채권의?이자수익", "유동화자산이자수익", re.sub(r"^\s*([0-9]+|[가-하])\.\s*", "", str(x)))
            if not hasattr(self, "_cf_labs"):
                t_ = self._statement_table(list(self.root.iter("TABLE")), "CF")
                self._cf_labs = {norm_label(syn2(text(cells(tr)[0]))) for tr in t_.iter("TR") if cells(tr)} if t_ is not None else set()
            if norm_label(syn2(label)) != norm_label(syn2(c[0][2]["label"])) and norm_label(syn2(c[0][2]["label"])) in self._cf_labs:
                nm = max(((sim(syn2(label), syn2(p["label"])), p) for p in self.pool.pairs
                          if p["sheet"] == "CF" and p["col"] == 0 and p["cur"] and (p["sheet"], p["row"]) not in self.consumed), key=lambda x: x[0], default=(0, None))
                if nm[0] >= 0.99 and nm[1] is not c[0][2]:
                    c = [(1.0, 1, nm[1])]
        nc = getattr(self, "row_ncols", 0)
        if c and nc >= 3:
            width = lambda p: sum(1 for q in self.pool.pairs if q["sheet"] == p["sheet"] and q["row"] == p["row"])
            c.sort(key=lambda x: -(x[0] + (0.4 if width(x[2]) >= nc else 0)))
        if c and nxt is not None:
            c.sort(key=lambda x: -(x[0] + (0.6 if x[2] is nxt else 0.3 if (x[2]["sheet"], x[2]["row"]) == hint[:2] else 0)))
        if c:
            s, sgn, p = c[0]
            self.row_hint = (p["sheet"], p["row"], p["col"])
            self.consumed.add((p["sheet"], p["row"]))
            self.table_src.setdefault(self.cur_table, []).append(p)
            self.last_pair = (p, sgn)
            self.stats["traced"] += 1
            if unit != 1 and is_won(p):
                self.last_won = p["cur"] * sgn
            return self.pool.cur_of(p, unit, sgn), f"{p['sheet']}!{p['row']} {p['label'][:20]}"

        accts = [p for p in self.pool.pairs if p["sheet"] in prefer and p["code"] and p["col"] == 0 and p["prev"]]
        cand = sorted(accts, key=lambda p: -sim(label, p["label"]))
        target = v * (1 if unit == 1 else 1000)
        for k in (2, 3):
            for combo in itertools.combinations(cand[:25], k):
                tot = sum(p["prev"] for p in combo)
                ok = tot == target if unit == 1 else abs(tot - target) < 500 * k
                if ok:
                    self.consumed.update((p["sheet"], p["row"]) for p in combo)
                    self.stats["sum_traced"] += 1
                    cur = sum(p["cur"] for p in combo)
                    self.last_won = cur if unit != 1 else None
                    if unit != 1:
                        cur = (cur / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP")
                    return cur, "합 " + "+".join(p["label"][:8] for p in combo)
        dv = self.delta_rule(label, unit)
        if dv is not None:
            self.last_won = self.delta_won if unit != 1 else None
            self.stats["traced"] += 1
            return dv, "증감 규칙"
        self.stats["unresolved"] += 1
        return None, "못 찾음"

    def delta_rule(self, label, unit):
        ""
        m = re.search(r"([가-힣A-Za-z]+?)(?:의)?\s*(감소\s*\(\s*증가\s*\)|증가\s*\(\s*감소\s*\))", label)
        if not m:
            return None
        name, kind = m.group(1), re.sub(r"\s", "", m.group(2))
        tb_ = getattr(self, "cur_tbl", None)
        amort_row = tb_ is not None and re.search(r"할인\s*발행\s*차금\s*상각", text(tb_))
        if re.search(r"사채$", name) and not amort_row and os.environ.get("SPC_DELTA_BOND_BOOK", "1") != "0":

            w = self._indirect_line(f"{name}의 증가(감소)", 1)
            if w is not None:
                self.delta_won = w
                return w if unit == 1 else (Decimal(w) / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP")
        bs = [p for p in self.pool.pairs if p["sheet"] == "BS" and p["code"] and p["col"] == 0]
        hit = [p for p in bs if norm_label(p["label"]) == norm_label(name)] if os.environ.get("SPC_DELTA_EXACT", "1") != "0" else []
        if not hit:
            hit = [p for p in bs if norm_label(p["label"]).endswith(name)]
        if not hit:
            hit = [p for p in bs if name in norm_label(p["label"]) or norm_label(p["label"]) in name]
        if name.endswith("법인세"):
            hit += [p for p in bs if "지방소득세" in p["label"] and p not in hit]
        if not hit:
            return None
        pv, cv = sum(p["prev"] for p in hit), sum(p["cur"] for p in hit)
        d = (pv - cv) if kind.startswith("감소") else (cv - pv)
        self.delta_won = d
        return d if unit == 1 else (d / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP")

    def _sum_ok(self, v, unit, prefer):
        ""
        accts = [p for p in self.pool.pairs if p["sheet"] in prefer and p["code"] and p["col"] == 0 and p["prev"]]
        target = v * (1 if unit == 1 else 1000)
        for k in (2, 3):
            for combo in itertools.combinations(accts[:25], k):
                tot = sum(p["prev"] for p in combo)
                if (tot == target) if unit == 1 else abs(tot - target) < 500 * k:
                    return True
        return False

    def run(self):
        tables = list(self.root.iter("TABLE"))
        self.kind = {}
        for sh in ("BS", "IS", "CF"):
            t = self._statement_table(tables, sh)
            if t is not None:
                self.kind[id(t)] = sh
        self.old_pre = self._old_periods(" ".join(self.root.itertext()))
        self.neg_re_habit = False
        for t in tables:
            for tr in t.iter("TR"):
                cs_ = cells(tr)
                if cs_ and re.search(r"이익잉여금\s*\(\s*결손금\s*\)", text(cs_[0])) and any((parse_num(text(c)) or 0) < 0 for c in cs_[1:]):
                    self.neg_re_habit = True
        self.face_dash = False
        for t in tables:
            trs_ = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs_) > 3 and "액면금액" in [re.sub(r"\s", "", text(c)) for c in cells(trs_[1])]:
                sub_ = [re.sub(r"\s", "", text(c)) for c in cells(trs_[1])]
                for tr in trs_[2:]:
                    cs_ = cells(tr)
                    if re.search(r"대손충당금|할인", text(cs_[0])) and len(cs_) - 1 == len(sub_):
                        for k, h in enumerate(sub_):
                            if h == "장부금액" and k > 0 and sub_[k - 1] == "액면금액" and parse_num(text(cs_[k + 1])) and text(cs_[k]).strip() in ("-", ""):
                                self.face_dash = True
        self.base_equity = next((copy.deepcopy(t) for t in tables if "자본금" in re.sub(r"\s", "", " ".join(text(c) for tr in list(t.iter("TR"))[:1] for c in cells(tr)))
                                 and re.search(r"당기초", " ".join(t.itertext()))), None)
        self.base_interim = bool(re.search(r"반\s*기|\d\s*분\s*기|당\s*분\s*기", " ".join(self.root.itertext())[:20000]))
        if self.annual is not None or self.sibling or os.environ.get("SPC_EXPAND_FIRST_FY", "1") != "0":
            if self._expand_first_period(tables):
                self.expanded_first = True
                tables = list(self.root.iter("TABLE"))
                self.kind = {}
                for sh in ("BS", "IS", "CF"):
                    t = self._statement_table(tables, sh)
                    if t is not None:
                        self.kind[id(t)] = sh
            elif self.annual is not None and os.environ.get("SPC_EXPAND_STMT", "1") != "0":
                only = {id(t) for t in tables if self.kind.get(id(t)) in ("IS", "CF") and grid(t) and not period_columns(grid(t))}
                if only and self._expand_first_period(tables, only=only):
                    tables = list(self.root.iter("TABLE"))
                    self.kind = {}
                    for sh in ("BS", "IS", "CF"):
                        t = self._statement_table(tables, sh)
                        if t is not None:
                            self.kind[id(t)] = sh
            if self.annual is not None:
                self._interim_prepare(tables)
        if self.annual is None and not self.sibling and os.environ.get("SPC_EXPAND_SINGLE", "1") != "0":
            if self.expand_single_period(tables):
                tables = list(self.root.iter("TABLE"))
        if self.annual is None and not self.sibling and os.environ.get("SPC_ROLL_MARKER_PAIR", "1") != "0":
            try:
                self.roll_marker_pairs(tables)
            except Exception as e:
                self.issues.append(f"[확인] roll_marker_pairs 건너뜀: {str(e)[:100]}")
        if self.sibling and os.environ.get("SPC_SIBLING_KUNIT", "1") != "0":
            last = max((k for k, x in enumerate(tables) if self.kind.get(id(x)) == "CF"), default=None)
            if last is not None:
                n_ = 0
                for x in tables[last + 1:]:
                    for c in x.iter():
                        if c.text and re.search(r"\(\s*단위\s*:\s*원\s*\)", c.text):
                            c.text = re.sub(r"\(\s*단위\s*:\s*원\s*\)", "(단위 : 천원)", c.text)
                            n_ += 1
                if n_:
                    self.issues.append(f"[셋팅] 서식 주석 표 단위 원 → 천원 {n_}곳(주석은 천원 관행)")
        if self.sibling and "_WP" in self.pool.wb.sheetnames and os.environ.get("SPC_SIB_WP", "1") != "0":
            if self.sibling_wp(tables):
                tables = list(self.root.iter("TABLE"))
        if self.sibling and os.environ.get("SPC_SIBLING_ROWS", "1") != "0":
            if self.sibling_rows(tables):
                tables = list(self.root.iter("TABLE"))
        if self.sibling and not getattr(self, "donors", None) and os.environ.get("SPC_SIB_BORROW", "1") != "0":
            self.issues.append("[진단] 주석 빌림 안 함: 같은 종류 후보 보고서(donors) 없음")
        if self.sibling and getattr(self, "donors", None) and os.environ.get("SPC_SIB_BORROW", "1") != "0":
            if self.sibling_borrow_notes():
                tables = list(self.root.iter("TABLE"))
        if self.sibling:
            for t in tables:
                g = grid(t)
                if g and period_columns(g) and not self._is_equity(g):
                    self.pit_a.add(id(t))
            self.issues.append("[셋팅] 다른 SPC 보고서를 서식으로 씀 - 숫자는 A 행 이름으로 찾음, 명세(차주·사채 회차·주주)는 확인 필요")
        hu = next((j for j, t in enumerate(tables) if re.search(r"감사참여|투입시간|전반감사계획|현장감사", text(t))), None)
        if hu is not None:
            for t in tables[hu:]:
                for tr, row in (grid(t) or []):
                    for cell, a, b in row:
                        if cell.tag != "TH" and (parse_num(text(cell)) is not None or re.search(r"\d{2,4}[.\-/]\d", text(cell))):
                            set_cell(cell, "")
            self.issues.append("[사람] 외부감사 실시내용(감사 인원·시간, 감사 진행 내역·일자)은 비워 둠 - 담당자가 채움")
            tables = tables[:hu]
        for i, t in enumerate(tables):
            g = grid(t)
            if not g or "---" in text(t) or id(t) in self.frozen:
                continue
            unit = table_unit(tables, i)
            self.cur_unit = unit
            if self.tax_table(t, g, unit, i):
                continue
            if self._is_equity(g):
                self.roll_equity(g, i)
                continue
            before = [[parse_num(text(c)) for c, a, b in row] for tr, row in g]
            pc = period_columns(g)
            k = self.kind.get(id(t))
            prefer = (k,) if k else (STATEMENT_SHEETS if unit == 1 else NOTE_SHEETS)
            self.cur_table = id(t)
            self.cur_tbl = t
            seen = {}
            unres, res = [], []
            m3 = {c for tr, row in g[:3] for cell, a, b in row if re.search(r"3\s*개\s*월", text(cell))
                  for c in range(a, b + 1)}
            for r, (tr, row) in enumerate(g):
                nums = [(cell, a, b, parse_num(text(cell))) for cell, a, b in row if cell.tag != "TH"]
                if not any(v is not None and text(cell) not in ("",) for cell, a, b, v in nums):
                    continue
                first = min((a for cell, a, b, v in nums if v is not None), default=99)
                label = row_label(row, first)
                if not label or CUR.search(label) and PRE.search(label):
                    continue
                if pc:
                    (ca, cb), (pa, pb) = pc
                    curs = [(cell, a, v) for cell, a, b, v in nums if ca <= a <= cb]
                    pres = [(cell, a, v) for cell, a, b, v in nums if pa <= a <= pb]

                    sf_blank = getattr(self, "samefy", False) and (k in ("IS", "CF") or id(t) in self.amap) and id(t) not in self.pit_a | self.pit_key
                    for _, (cell, a, v) in enumerate(pres if id(t) not in self.pit_a | self.pit_key else []):
                        if sf_blank:
                            if text(cell) != "" and set_cell(cell, ""):
                                self.stats["samefy_blank"] = self.stats.get("samefy_blank", 0) + 1
                                if id(t) not in getattr(self, "_sf_tabs", set()):
                                    self._sf_tabs = getattr(self, "_sf_tabs", set()) | {id(t)}
                                    self.issues.append(f"[확인] 표{i}: 바탕이 같은 사업연도 직전 보고서라 전기(전년 같은 기간) 칸을 비움 - 전년 같은 기간 자료로 채울 것")
                            continue
                        src = next((x for x in curs if x[1] - ca == a - pa), None)
                        if src is not None and set_cell(cell, text(src[0])):
                            self.stats["shift"] += 1
                    self.row_hint = None
                    self.row_ncols = sum(1 for cell, a, v in curs if text(cell) != "")
                    occ = seen.get(norm_label(label), 0)
                    seen[norm_label(label)] = occ + 1
                    for cell, a, v in curs:
                        if text(cell) == "":
                            continue
                        if (self.annual is not None or self.sibling) and a in m3:
                            q = self.q3_value(label)
                            if q is None:
                                self.issues.append(f"[확인] 표{i} '{label[:30]}': 3개월 금액이 A에 없음 - 비움")
                                set_cell(cell, "")
                            else:
                                set_cell(cell, fmt_num(q))
                                self.stats["traced"] += 1
                            continue
                        self.col_head = " ".join(text(c2) for tr2, row2 in g[:3] for c2, a2, b2 in row2 if a2 <= a <= b2 and c2 is not cell)
                        key = akey = v
                        if id(t) in self.amap:
                            key = self._annual_key(self.amap[id(t)], label, occ, a - ca, cb - ca + 1)
                            if key == "3M":
                                self.issues.append(f"[확인] 표{i} '{label[:30]}': 3개월 금액은 A에 없음 - 비움")
                                set_cell(cell, "")
                                continue
                            akey = key
                            if key is None:
                                key = v
                        nv = None
                        if id(t) in self.amap and id(t) not in self.pit_key:
                            nv, why = self.label_trace(label, unit, prefer, a - ca, exact=True, ref=v)
                        if id(t) in self.pit_a:
                            nv, why = self.label_trace(label, unit, prefer, a - ca)
                            if nv is not None and self.last_pair and not any("할인" in row_label(r3, 1) for t3, r3 in g):
                                nv = self._net_contra(nv, unit)
                            if nv is None and GENERIC.match(label.strip()):
                                why = "합계 - 아래에서 명세 합으로"
                        elif nv is None:
                            nv, why = self.trace(key, label, unit, prefer)
                        if nv is None and self.annual is not None:
                            nv, why = self.label_trace(label, unit, prefer, a - ca, ref=v, fuzzy=id(t) in self.amap)
                        if key is not None and key != "3M":
                            (unres if nv is None else res).append((cell, key, nv, label))
                        self._put(cell, nv, why, i, label)
                        if id(t) in self.pit_key:
                            pcell = next((x for x in pres if x[1] - pa == a - ca), None)
                            if pcell is not None:
                                pv = akey if isinstance(akey, Decimal) else (self.last_pair[0]["prev"] * self.last_pair[1]
                                                                             if nv is not None and self.last_pair and unit == 1 else None)
                                set_cell(pcell[0], fmt_num(pv) if pv is not None else "")
                        if id(t) in self.pit_a:
                            pcell = next((x for x in pres if x[1] - pa == a - ca), None)
                            if pcell is not None and nv is not None and self.last_pair:
                                pp, sg = self.last_pair
                                pv = pp["prev"] * sg
                                if unit != 1 and is_won(pp):
                                    pv = (pv / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP")
                                set_cell(pcell[0], fmt_num(pv))
                                self.stats["shift"] += 1
                            elif pcell is not None:
                                set_cell(pcell[0], "")
                else:
                    for cell, a, b, v in nums:
                        if v is None or text(cell) == "":
                            continue
                        if self.sibling:
                            self._lt_last = None
                            nv, why = self.label_trace(label, unit, prefer, a)
                            if nv is None and tuple(prefer) != tuple(STATEMENT_SHEETS):
                                nv, why = self.label_trace(label, unit, STATEMENT_SHEETS, a)
                            p_ = self._lt_last
                            if nv is not None and p_ and self.kind.get(id(t)) and norm_label(p_["label"]) != norm_label(label) \
                                    and not GENERIC.match(label.strip()) and id(row) not in getattr(self, "_renamed", set()):
                                c0 = row[0][0]
                                old_ = text(c0)
                                m_ = re.match(r"^(\s*(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.|\d+\.)?\s*)(.*?)(\s*\(주석[^)]*\))?\s*$", old_)
                                newname = re.sub(r"^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.|\d+\.)\s*", "", str(p_["label"])).strip()
                                if m_ and newname and set_cell(c0, f"{m_.group(1)}{newname}{m_.group(3) or ''}"):
                                    self.__dict__.setdefault("_renamed", set()).add(id(row))
                                    self.issues.append(f"[셋팅] 표{i} 계정 이름 '{m_.group(2)}' → A '{newname}'(서식 SPC 이름)")
                        else:
                            nv, why = self.trace(v, label, unit, prefer)
                            if nv is None and os.environ.get("SPC_LABEL_FALLBACK", "0") == "1" and not GENERIC.match(label.strip()) \
                                    and len([x for x in nums if x[3] is not None]) == 1:

                                nv, why = self.label_trace(label, unit, STATEMENT_SHEETS, a)
                                if nv is not None:
                                    why = (why or "") + " (이름으로 찾음 - 확인)"
                        if nv is None and TOC_ROW.search(label) and os.environ.get("SPC_DSD_TOC_KEEP", "1") != "0":

                            if not getattr(self, "_toc_noted", False):
                                self._toc_noted = True
                                self.issues.append(f"[확인] 표{i} 목차: 쪽 번호는 서식 값 그대로 - 최종 쪽수와 맞는지 확인")
                            continue
                        if nv is None:
                            if self.sibling and text(cell).strip() not in ("", "-"):
                                old_v = text(cell)
                                set_cell(cell, "")
                                self.issues.append(f"[확인] 표{i} '{label[:30]}': 서식 SPC 값 '{old_v}' 지움 - 이 SPC 값 입력 필요")
                            else:
                                _rowv = [x[3] for x in nums if x[3] is not None]
                                if self._kept_is_a_prev(label, v, unit) or (len(_rowv) >= 2 and v == _rowv[-1] and os.environ.get("SPC_KEPT_ROW_OK", "1") != "0"
                                                                            and self._kept_is_a_prev(label, _rowv[-1], unit)):
                                    self.stats["kept_prev_ok"] = self.stats.get("kept_prev_ok", 0) + 1
                                else:
                                    self.issues.append(f"[확인] 표{i} '{label[:30]}': '{text(cell)}' 출처를 A에서 못 찾아 직전 값 유지")
                            continue
                        self._put(cell, nv, why, i, label)
            if id(t) in self.pit_a:
                start = first_body_row(g)
                for r2 in range(start, len(g)):
                    tr2, row2 = g[r2]
                    if not GENERIC.match(row_label(row2, 1).strip()):
                        continue
                    for cell2, a2, b2 in row2[1:]:
                        if text(cell2) == "" and cell2.tag != "TH":
                            vals = [parse_num(text(c3)) for tr3, row3 in g[start:r2] for c3, a3, b3 in row3[1:] if a3 == a2]
                            if any(x is not None for x in vals):
                                set_cell(cell2, fmt_num(sum(x for x in vals if x is not None)))
                    start = r2 + 1
            if unres and self.annual is not None:
                tot = sum(x[1] for x in unres)
                if any(nv == key == tot for _, key, nv, _ in res):
                    for cell, key, _, lab in unres:
                        set_cell(cell, fmt_num(key))
                        self.issues.append(f"[정리] 표{i} '{lab[:30]}': A에 명세가 없으나 합계가 그대로라 직전 값 {fmt_num(key)} 유지")
            if unres and not k and os.environ.get("SPC_UNRES_COLTOT", "1") != "0":

                pos_ = {id(c): a for tr_, row_ in g for c, a, b in row_}
                isTot = lambda lab: bool(re.search(r"합\s*계|총\s*계|^\s*계\s*$", lab))
                cols_ = {}
                for cell, key, nv, lab in unres:
                    if text(cell).strip() == "" and key is not None:
                        cols_.setdefault(pos_.get(id(cell)), []).append((cell, key, lab))
                kept_any, pend = False, []
                for a_, items in cols_.items():
                    det = [x for x in items if not isTot(x[2])]
                    tots_u = [x for x in items if isTot(x[2])]
                    tot_r = [(key, nv) for cell, key, nv, lab in res if isTot(lab) and pos_.get(id(cell)) == a_]
                    if det and tot_r and any(key == nv == sum(x[1] for x in det) for key, nv in tot_r):
                        for cell, key, lab in det:
                            set_cell(cell, fmt_num(key))
                        kept_any = True
                        self.issues.append(f"[정리] 표{i} 열 명세 {len(det)}칸: A에 없으나 그 열 합계가 그대로라 직전 값 유지 - 확인")
                    elif det and len(tots_u) == 1 and tots_u[0][1] == sum(x[1] for x in det):
                        pend.append(det + tots_u)
                if os.environ.get("SPC_UNRES_RESID", "1") != "0":

                    for a_, items in cols_.items():
                        det = [x for x in items if not isTot(x[2])]
                        if len(det) != 1 or any(isTot(x[2]) for x in items):
                            continue
                        tot_r = [(cell, nv) for cell, key, nv, lab in res if isTot(lab) and pos_.get(id(cell)) == a_]
                        if len(tot_r) != 1:
                            continue
                        others = [parse_num(text(c)) if text(c).strip() not in ("-",) else Decimal(0)
                                  for tr_, row_ in g[1:] for c, aa, bb in row_ if aa == a_ and c is not det[0][0]
                                  and c is not tot_r[0][0] and not isTot(row_label(row_, 99))
                                  and (parse_num(text(c)) is not None or text(c).strip() in ("-", ""))]
                        if not others or any(x is None for x in others):
                            continue
                        tv = parse_num(text(tot_r[0][0]))
                        if tv is None:
                            continue
                        r_ = tv - sum(others)
                        if r_ >= 0:
                            set_cell(det[0][0], fmt_num(r_))
                            self.issues.append(f"[확인] 표{i} '{det[0][2][:30]}' = 열 합계 − 나머지 {fmt_num(r_)}(A에 줄이 없음)")
                if kept_any:
                    for items in pend:
                        for cell, key, lab in items:
                            set_cell(cell, fmt_num(key))
                        self.issues.append(f"[정리] 표{i} 열 명세·합계 {len(items)}칸: 직전 값 유지(같은 표 다른 열 합계가 그대로) - 확인")
            g, before = self.drop_dormant_rows(t, g, before, statement=bool(k), ti=i)
            if not k and id(t) in self.amap and id(t) not in self.pit_key and pc:
                g, before = self.insert_annual_children(t, g, before, pc, unit, i)
            if not k:
                g, before = self.drop_zero_delta_rows(t, g, before)
                g, before = self.insert_note_rows(t, g, before, pc, i)
                self.fix_totals(g, before, i)
        self.insert_new_accounts(tables)
        self.flip_retained(tables)
        self.flip_net_loss(tables)
        self.interim_period_words(tables)
        self.roll_cp_issues(tables)
        self.cf_tax_split(tables)
        self.net_expense_refunds(tables)
        self.cf_cash_totals(tables)
        self.copy_note_blocks(tables)
        self.rebuild_equity(tables)
        try:
            self.equity_ni_name(tables)
        except Exception as e:
            self.issues.append(f"[확인] equity_ni_name 건너뜀: {str(e)[:100]}")
        try:
            self.equity_roll4(tables)
        except Exception as e:
            self.issues.append(f"[확인] equity_roll4 건너뜀: {str(e)[:100]}")
        try:
            self.interim_equity_from_base(tables)
        except Exception as e:
            self.issues.append(f"[확인] interim_equity_from_base 건너뜀: {str(e)[:100]}")
        self.sce_dup_block(tables)
        self.rebuild_re(tables)
        self.re_carry_in(tables)
        self.re_deficit_sign(tables)
        try:
            self.add_prior_marker_tables()
        except Exception as e:
            self.issues.append(f"[확인] add_prior_marker_tables 건너뜀: {str(e)[:80]}")
        try:
            self.interim_prior_from_annual()
        except Exception as e:
            self.issues.append(f"[확인] interim_prior_from_annual 건너뜀: {str(e)[:80]}")
        try:
            self.interim_prior_marker_pit()
        except Exception as e:
            self.issues.append(f"[확인] interim_prior_marker_pit 건너뜀: {str(e)[:80]}")
        self.roll_prior_tables(tables)
        try:
            self.rebuild_related_party(tables)
        except Exception as e:
            self.issues.append(f"[확인] 특수관계자 거래 표 다시 짜기 실패: {str(e)[:80]}")
        self.sibling_names(tables)
        self.deficit_rows(tables)
        self.sibling_bond_table(tables)
        try:
            self.sibling_bond_face_tables(tables)
        except Exception as e:
            self.issues.append(f"[확인] sibling_bond_face_tables 건너뜀: {str(e)[:80]}")
        self.sibling_loan_tables(tables)
        self.sibling_cf_subtotals(tables)
        self.sibling_cf_gross(tables)
        self.interim_relabel(tables)
        for step in (self.prev_from_annual, self.cf_missing_items, self.is_missing_rows, self.roman_labels, self.bs_equity_sections, self.gana_renumber, self.bs_deficit_label, self.fund_unit_text, self.fund_per_unit, self.ratio_rows, self.fill_shareholders, self.fill_loans, self.fill_maturity, self.fill_bond_face, self.bond_book_rows, self.movement_from_bs, self.movement_prior_from_annual, self.fill_indirect_blanks, self.sibling_indirect, self.sibling_maturity, self.sibling_movement, self.sibling_fin_names, self.shareholder_capital, self.face_col_allowance, self.re_full_dividend,
                     self.fill_related_capital, self.new_allowance_table, self.fill_from_prev_neighbors, self.fund_equity_roll, self.sibling_equity_wp, self.fin_asset_net, self.cf_outflow_sign, self.cf_missing_items, self.mech_fixes, self.cost_book_round, self.prior_block_dedup):
            try:
                step(tables)
            except Exception as e:
                self.issues.append(f"[확인] {step.__name__} 건너뜀: {str(e)[:100]}")
        try:
            self.debt_holdings_zero(tables)
        except Exception as e:
            self.issues.append(f"[확인] debt_holdings_zero 건너뜀: {str(e)[:100]}")
        try:
            self.share_pct_fix(tables)
        except Exception as e:
            self.issues.append(f"[확인] share_pct_fix 건너뜀: {str(e)[:100]}")
        try:
            self.interim_add_prior_group(tables)
        except Exception as e:
            self.issues.append(f"[확인] interim_add_prior_group 건너뜀: {str(e)[:100]}")
        try:
            self.land_price_from_wp(tables)
        except Exception as e:
            self.issues.append(f"[확인] land_price_from_wp 건너뜀: {str(e)[:100]}")
        try:
            self.holdings_reorder(tables)
        except Exception as e:
            self.issues.append(f"[확인] holdings_reorder 건너뜀: {str(e)[:100]}")
        self.sibling_fin_tables(tables)
        self.sibling_finish(tables)
        self.stale_holdings(tables)
        try:
            self.sibling_equity_holdings(tables)
        except Exception as e:
            self.issues.append(f"[확인] sibling_equity_holdings 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_debt_holdings(tables)
        except Exception as e:
            self.issues.append(f"[확인] sibling_debt_holdings 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_asset_mix(tables)
        except Exception as e:
            self.issues.append(f"[확인] sibling_asset_mix 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_fee_payable(tables)
            self.sibling_fee_payee(tables)
            self.sibling_note_rows(tables)
            self.sibling_bond_list(tables)
            self.sibling_shareholders(tables)
            self.sibling_rf_fill(tables)
        except Exception as e:
            self.issues.append(f"[확인] sibling_fee_payable 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_won_blocks(tables)
        except Exception as e:
            self.issues.append(f"[확인] sibling_won_blocks 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_cf_tail(tables)
        except Exception as e:
            self.issues.append(f"[확인] sibling_cf_tail 건너뜀: {str(e)[:100]}")
        try:
            self.cf_formula_label(tables)
        except Exception as e:
            self.issues.append(f"[확인] cf_formula_label 건너뜀: {str(e)[:100]}")
        try:
            self.cf_activity_names(tables)
        except Exception as e:
            self.issues.append(f"[확인] cf_activity_names 건너뜀: {str(e)[:100]}")
        try:
            self.fee_table_residual(tables)
        except Exception as e:
            self.issues.append(f"[확인] fee_table_residual 건너뜀: {str(e)[:100]}")
        try:
            self.holdings_qty_fill(tables)
        except Exception as e:
            self.issues.append(f"[확인] holdings_qty_fill 건너뜀: {str(e)[:100]}")
        try:
            self.paren_renumber(tables)
        except Exception as e:
            self.issues.append(f"[확인] paren_renumber 건너뜀: {str(e)[:100]}")
        try:
            self.equity_row_balance(tables)
            self.equity_stale_move(tables)
        except Exception as e:
            self.issues.append(f"[확인] equity_row_balance 건너뜀: {str(e)[:100]}")
        try:
            self.holdings_note_block(tables)
        except Exception as e:
            self.issues.append(f"[확인] holdings_note_block 건너뜀: {str(e)[:100]}")
        try:
            self.shareholder_restore(tables)
        except Exception as e:
            self.issues.append(f"[확인] shareholder_restore 건너뜀: {str(e)[:100]}")
        try:
            self.capint_from_sheet(tables)
        except Exception as e:
            self.issues.append(f"[확인] capint_from_sheet 건너뜀: {str(e)[:100]}")
        try:
            self.rollforward_flat(tables)
        except Exception as e:
            self.issues.append(f"[확인] rollforward_flat 건너뜀: {str(e)[:100]}")
        try:
            self.rollforward_vertical(tables)
        except Exception as e:
            self.issues.append(f"[확인] rollforward_vertical 건너뜀: {str(e)[:100]}")
        try:
            self.capital_shares_from_bs(tables)
        except Exception as e:
            self.issues.append(f"[확인] capital_shares_from_bs 건너뜀: {str(e)[:100]}")
        try:
            self.fee_payable_from_note(tables)
        except Exception as e:
            self.issues.append(f"[확인] fee_payable_from_note 건너뜀: {str(e)[:100]}")
        try:
            self.lender_residual(tables)
            self.interim_prev_header(tables)
        except Exception as e:
            self.issues.append(f"[확인] lender_residual 건너뜀: {str(e)[:100]}")
        try:
            self.fund_fee_payable(tables)
        except Exception as e:
            self.issues.append(f"[확인] fund_fee_payable 건너뜀: {str(e)[:100]}")
        try:
            self.rp_balance_interim(tables)
        except Exception as e:
            self.issues.append(f"[확인] rp_balance_interim 건너뜀: {str(e)[:100]}")
        try:
            self.maturity_from_lenders(tables)
        except Exception as e:
            self.issues.append(f"[확인] maturity_from_lenders 건너뜀: {str(e)[:100]}")
        try:
            self.renamed_from_wp(tables)
        except Exception as e:
            self.issues.append(f"[확인] renamed_from_wp 건너뜀: {str(e)[:100]}")
        try:
            self.roman_formula_fill(tables)
        except Exception as e:
            self.issues.append(f"[확인] roman_formula_fill 건너뜀: {str(e)[:100]}")
        self.roll_text()
        for c_, t_ in getattr(self, "_keep_text", []):
            set_cell(c_, t_)
        try:
            self.first_period_text()
        except Exception as e:
            self.issues.append(f"[확인] first_period_text 건너뜀: {str(e)[:100]}")
        try:
            self.interim_other_matters()
        except Exception as e:
            self.issues.append(f"[확인] interim_other_matters 건너뜀: {str(e)[:100]}")
        if os.environ.get("SPC_EQ_DATES", "1") != "0":
            self.fix_equity_dates()
        try:
            if getattr(self, "expanded_first", False) and os.environ.get("SPC_PERIOD_PHRASE", "1") != "0":
                self.period_phrases()
        except Exception as e:
            self.issues.append(f"[확인] period_phrases 건너뜀: {str(e)[:100]}")
        try:
            self.text_dates(list(self.root.iter("TABLE")))
        except Exception as e:
            self.issues.append(f"[확인] text_dates 건너뜀: {str(e)[:100]}")
        if self.sibling and os.environ.get("SPC_SIBLING_BS", "1") != "0":
            try:
                self.sibling_bs(list(self.root.iter("TABLE")))
            except Exception as e:
                self.issues.append(f"[확인] sibling_bs 건너뜀: {str(e)[:100]}")
        if self.sibling and os.environ.get("SPC_DROP_PRIOR_FLOW", "1") != "0":
            try:
                self.drop_prior_flow(list(self.root.iter("TABLE")))
            except Exception as e:
                self.issues.append(f"[확인] drop_prior_flow 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_text()
            self.sibling_overview()
            try:
                self.sibling_overview_mask()
            except Exception as e:
                self.issues.append(f"[확인] sibling_overview_mask 건너뜀: {str(e)[:100]}")
            self.sibling_scrub_names()
            self.sibling_scrub_text()
            self.sibling_drop_prior_cols()
        except Exception as e:
            self.issues.append(f"[확인] sibling_text 건너뜀: {str(e)[:100]}")
        try:
            self.fill_3m(list(self.root.iter("TABLE")))
        except Exception as e:
            self.issues.append(f"[확인] fill_3m 건너뜀: {str(e)[:100]}")
        try:
            self.recent_labels(list(self.root.iter("TABLE")))
        except Exception as e:
            self.issues.append(f"[확인] recent_labels 건너뜀: {str(e)[:100]}")
        try:
            self.collapse_kept_parcels()
        except Exception as e:
            self.issues.append(f"[확인] collapse_kept_parcels 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_leak_guard()
        except Exception as e:
            self.issues.append(f"[확인] sibling_leak_guard 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_cf_increase()
        except Exception as e:
            self.issues.append(f"[확인] sibling_cf_increase 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_scrub_template_names()
        except Exception as e:
            self.issues.append(f"[확인] sibling_scrub_template_names 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_scrub_rows()
        except Exception as e:
            self.issues.append(f"[확인] sibling_scrub_rows 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_unsourced_mask()
        except Exception as e:
            self.issues.append(f"[확인] sibling_unsourced_mask 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_is_subtotals()
        except Exception as e:
            self.issues.append(f"[확인] sibling_is_subtotals 건너뜀: {str(e)[:100]}")
        try:
            self.sibling_blank_prior_flow()
        except Exception as e:
            self.issues.append(f"[확인] sibling_blank_prior_flow 건너뜀: {str(e)[:100]}")
        return self

    TPL_CO = re.compile(r"(주식회사|㈜|\(주\)|유한회사|\(유\)|보험|증권|캐피탈|자산운용|네트웍스|코리아)")
    TPL_PERSON_HEAD = re.compile(r"주\s*주\s*명|사\s*원\s*명|성\s*명|출자자")

    def _own_names(self):
        ""
        own = " ".join(str(p.get("label") or "") for p in self.pool.pairs)
        sd = getattr(self, "spc_dir", None)
        if sd and os.path.isdir(str(sd)):
            n = 0
            for r, ds, fs in os.walk(sd):
                own += " " + " ".join(ds + fs)
                n += len(fs) + len(ds)
                if n > 20000:
                    break
        return re.sub(r"\s", "", own)

    def sibling_unsourced_mask(self):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_UNSRC", "1") == "0":
            return
        wb = self.pool.wb
        dates, pct, txt = set(), set(), []
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    if isinstance(v, (dt.datetime, dt.date)):
                        dates.add(v.strftime("%Y%m%d"))
                    elif isinstance(v, str):
                        txt.append(v)
                        for y, mo, d in re.findall(r"(20\d\d)\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})", v):
                            dates.add(f"{y}{int(mo):02d}{int(d):02d}")
                        for q in re.findall(r"(\d+(?:\.\d+)?)\s*%", v):
                            pct.add(round(float(q), 2))
                    elif isinstance(v, float) and 0 < v < 0.5:
                        pct.add(round(v * 100, 2))
        atext = re.sub(r"\s", "", " ".join(txt))
        own = self._own_names()
        ROLE = ("수탁", "대리", "주관", "거래", "주거래", "예금", "시중", "일반", "특수", "한국", "외국", "국내", "해외",
                "저축", "지방", "인터넷", "중앙", "산업", "투자", "금융", "각", "해당", "타", "기타")
        DRX = re.compile(r"(20\d\d)(\s*[.\-]\s*|\s*년\s*)(\d{1,2})(\s*[.\-]\s*|\s*월\s*)(\d{1,2})(\s*일)?")
        ORG = re.compile(r"([가-힣A-Za-z]{2,12})(투자증권|증권|은행|캐피탈|자산운용|신탁)")
        n = [0, 0, 0]

        def fix(s, rate, orgs=True):
            def dr(m):
                if f"{m.group(1)}{int(m.group(3)):02d}{int(m.group(5)):02d}" in dates:
                    return m.group(0)
                n[0] += 1
                return "○○"

            def orr(m):
                w = m.group(0)
                if m.group(1) in ROLE or m.group(1).endswith(("의", "및", "은", "는")) or w in atext or w in own:
                    return w
                if family and not any(x in w for x in lenders):
                    return w
                n[1] += 1
                return "○○"

            def pr(m):
                if round(float(m.group(1)), 2) in pct:
                    return m.group(0)
                n[2] += 1
                return "○○%"
            s2 = DRX.sub(dr, s)
            s2 = ORG.sub(orr, s2) if orgs else s2
            return re.sub(r"(\d+(?:\.\d+)?)\s*%", pr, s2) if rate else s2
        body = self.root.find("BODY")
        if body is None:
            return
        rate_tabs = {id(t) for t in body.iter("TABLE") if "이자율" in text(t) or "금리" in text(t)}
        LOAN = ("차입", "대출", "이자율", "금리", "대주", "신용공여")
        family = bool(getattr(self, "sib_family", False)) or os.environ.get("SPC_SIB_FAMILY") == "1"
        loan_tabs = {id(t) for t in body.iter("TABLE") if any(w in text(t) for w in LOAN)}
        lenders = set()
        for t in body.iter("TABLE"):
            if id(t) in rate_tabs and any(w in text(t) for w in ("차입", "대주", "대출")):
                lenders |= {m.group(0) for m in ORG.finditer(text(t))}
        for e in body.iter():
            for s_ in (e.text, e.tail):
                if s_ and any(w in s_ for w in ("차입", "대출", "대주")):
                    lenders |= {m.group(0) for m in ORG.finditer(s_)}
        if family:
            lenders = {w for w in lenders if not (w in atext or w in own)}
            fixed = getattr(self, "sib_mask_names", None) or [x for x in os.environ.get("SPC_SIB_MASK_NAMES", "").split("|") if x]
            if fixed:
                lenders = set(fixed)
        par = {c: p for p in body.iter() for c in p}
        for e in body.iter():
            if e.tag in ("TABLE", "TBODY", "THEAD", "TR", "COLGROUP", "COL"):
                continue
            x, rate, loan = e, False, False
            while x is not None:
                if x.tag == "TABLE":
                    rate, loan = id(x) in rate_tabs, id(x) in loan_tabs
                    break
                x = par.get(x)
            for attr in ("text", "tail"):
                s = getattr(e, attr)
                if s and (re.search(r"20\d\d", s) or ORG.search(s) or ("%" in s and (rate or "이자율" in s or "금리" in s))):
                    s2 = fix(s, rate or "이자율" in s or "금리" in s)
                    if s2 != s:
                        setattr(e, attr, s2)
                        if attr == "text" and e.tag == "TU" and "PERIOD" in (e.get("AUNIT") or ""):
                            e.set("AUNITVALUE", "")
        if any(n):
            self.issues.append(f"[확인] 첫 보고서: 조서(A)에 근거 없는 서식 값 - 날짜 {n[0]}·기관명 {n[1]}·이자율 {n[2]}곳을 '○○'로 비움"
                               f"(차입처·차입일·만기·이자율은 계약서, 보고서일은 사람)")
        self.stats["unsourced_mask"] = sum(n)

    def sibling_scrub_template_names(self):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_TPL_NAMES", "1") == "0":
            return
        try:
            src = load_dsd(self.prior_path)[1]
        except Exception:
            return
        CORE = lambda x: re.sub(r"주식회사|㈜|\(주\)|유한회사|\(유\)|\s", "", x)
        names = set()
        for t in src.iter("TABLE"):
            trs = list(t.iter("TR"))
            hk = next((k for k, tr in enumerate(trs[:3]) if self.TPL_PERSON_HEAD.search(text(tr))), None)
            person = hk is not None
            for tr in (trs[hk + 1:] if person else trs):
                for j, c in enumerate(cells(tr)):
                    x = text(c).strip()
                    if not x or parse_num(x) is not None or len(x) > 30 or re.search(r"합\s*계|소\s*계|\d{4}", x):
                        continue
                    if (person and j == 0 and re.fullmatch(r"[가-힣\s]{2,8}", x)) or self.TPL_CO.search(x):
                        k_ = CORE(x)
                        if len(k_) >= 3 and not re.fullmatch(r"[가-힣]{0,2}(보험|증권|은행|캐피탈|자산운용)", k_):
                            names.add(k_)
        if not names:
            return
        own = self._own_names() + " " + " ".join(sorted(getattr(self, "_wp_names", set())))
        spc_ = norm_label(self.pool.info.get("회사명") or "")
        bad = {n for n in names if n not in own and n not in spc_}
        if not bad:
            return
        rx = re.compile("|".join(r"(?:주식회사\s*|㈜\s*)?" + r"\s*".join(map(re.escape, n)) + r"(?:\s*\(주\)|\s*㈜|\s*주식회사|\s*유한회사|\s*\(유\))?"
                                 for n in sorted(bad, key=len, reverse=True)))
        for ti, t in enumerate(self.root.iter("TABLE")):
            if self.kind.get(id(t)) in ("BS", "IS", "CF"):
                continue
            k = 0
            for c in t.iter():
                if c.tag in ("TD", "TE", "TU") and len(text(c)) <= 40 and CORE(text(c)) in bad:
                    set_cell(c, "")
                    k += 1
            if k:
                self.issues.append(f"[확인] 표{ti} 서식 SPC 이름 {k}칸 비움(서식 보고서의 주주·회사 이름, 이 SPC 자료에 없음) - 이 SPC 명세 입력")
        n_p = 0
        for p in self.root.iter("P"):
            if not rx.search(text(p)):
                continue
            for el in p.iter():
                for attr in ("text", "tail"):
                    v = getattr(el, attr)
                    if v:
                        v2, n_ = rx.subn("○○", v)
                        if n_:
                            setattr(el, attr, v2)
                            n_p += n_
        if n_p:
            self.issues.append(f"[확인] 문단 속 서식 SPC 회사·사람 이름 {n_p}곳을 '○○'으로 막음(이 SPC 자료에 없는 이름) - 이 SPC 사실로 입력")

    def sibling_scrub_rows(self):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_SCRUB_ROWS", "1") == "0":
            return
        flagged = set()
        for x in self.issues:
            m = re.match(r"^\[확인\] 표(\d+) .*서식 SPC (값 '|숫자 )", str(x))
            if m:
                flagged.add(int(m.group(1)))
        DATA0 = re.compile(r"\d+(\.\d+)?\s*%|CD\s*\+|\d{4}[-.]\d{2}[-.]\d{2}")
        for ti, t in enumerate(self.root.iter("TABLE")):
            cs_ = [text(c).strip() for c in t.iter() if c.tag in ("TD", "TE", "TU")]
            if cs_ and not any((parse_num(x) is not None and abs(parse_num(x)) >= 1000) for x in cs_) and sum(1 for x in cs_ if DATA0.search(x)) >= 2:
                flagged.add(ti)
        if not flagged:
            return
        alabs = {norm_label(p["label"]) for p in self.pool.pairs if p.get("label")}
        keep_first = lambda t_: bool(GENERIC.match(t_.strip())) or re.fullmatch(r"합\s*계|소\s*계|계", t_.strip()) is not None or \
            any(a_ and (a_ == norm_label(t_) or (len(a_) >= 3 and a_ in norm_label(t_))) for a_ in alabs)
        for ti, t in enumerate(self.root.iter("TABLE")):
            if ti not in flagged or self.kind.get(id(t)) in ("BS", "IS", "CF") or self._is_equity(grid(t) or []):
                continue
            g = grid(t)
            if not g or len(g) < 3:
                continue
            n_rows = 0
            DATA_ = re.compile(r"\d{1,3}(,\d{3})+|\d+(\.\d+)?\s*%|CD\s*\+|\d{4}[-.]\d{2}[-.]\d{2}|^\(?\d+\)?$")
            hk = next((k for k, (tr, row) in enumerate(g) if any(DATA_.search(text(c).strip()) for c, a, b in row[1:])), None)
            for k, (tr, row) in enumerate(g):
                if hk is None or k < hk or all(c.tag == "TH" for c, a, b in row):
                    continue
                vals = [parse_num(text(c)) for c, a, b in row[1:]]
                if any(v is not None and abs(v) >= 1000 for v in vals):
                    continue
                touched = False
                for j, (c, a, b) in enumerate(row):
                    tx = text(c).strip()
                    if not tx or tx == "-" or c.tag == "TH":
                        continue
                    if j == 0 and (keep_first(tx) or a > 0 or not re.search(r"[가-힣A-Za-z]", tx) or re.match(r"^\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+|\d+|[가-하])\.", tx)):
                        continue
                    if j > 0 and id(c) in self.won and os.environ.get("SPC_SCRUB_KEEP_WON", "1") != "0":
                        continue
                    set_cell(c, "")
                    touched = True
                if touched:
                    n_rows += 1
            if n_rows:
                self.issues.append(f"[확인] 표{ti} 서식 SPC 명세 {n_rows}줄의 이름·비율 칸 비움(금액이 지워진 줄 - 서식 SPC 사람·회사·조건) - 이 SPC 명세 입력")

    def sibling_is_subtotals(self):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_IS_SUB", "1") == "0":
            return
        KEY = [("Ⅰ", r"영업수익"), ("Ⅱ", r"영업비용"), ("Ⅲ", r"영업(이익|손익|손실)"), ("Ⅳ", r"영업외수익"), ("Ⅴ", r"영업외비용"),
               ("Ⅵ", r"법인세비용차감전"), ("Ⅶ", r"법인세비용(?!차감)"), ("Ⅷ", r"(당|반|분)?기?순(이익|손익|손실)")]
        for ti, t in enumerate(self.root.iter("TABLE")):
            if self.kind.get(id(t)) != "IS":
                continue
            g = grid(t)
            pcs = period_columns(g) if g else None
            if not pcs:
                continue
            (ca, cb), _ = pcs
            rows = {}
            for tr, row in g:
                lab = re.sub(r"\s", "", row_label(row, 1) or (text(row[0][0]) if row else ""))
                for k, pat in KEY:
                    if k not in rows and re.match(r"^" + k + r"\.", lab) and re.search(pat, lab):
                        rows[k] = {a: c for c, a, b in row if ca <= a and b <= cb}
            if not {"Ⅰ", "Ⅱ", "Ⅲ"} <= set(rows):
                continue
            val = lambda k, a: (parse_num(text(rows[k][a])) if k in rows and a in rows[k] else None)
            n = 0
            for a in rows["Ⅰ"]:
                v1, v2 = val("Ⅰ", a), val("Ⅱ", a)
                if v1 is None or v2 is None:
                    continue
                calc = {"Ⅲ": v1 - v2}
                if all(val(k, a) is not None for k in ("Ⅳ", "Ⅴ")):
                    calc["Ⅵ"] = calc["Ⅲ"] + val("Ⅳ", a) - val("Ⅴ", a)
                    if val("Ⅶ", a) is not None:
                        calc["Ⅷ"] = calc["Ⅵ"] - val("Ⅶ", a)
                for k, v in calc.items():
                    c = rows.get(k, {}).get(a)
                    if c is not None and (text(c).strip() == "" or (text(c).strip() in ("-", "0") and v != 0)):
                        set_cell(c, fmt_num(v))
                        n += 1
            if n:
                self.issues = [x for x in self.issues if not (str(x).startswith(f"[확인] 표{ti} '") and re.search(r"이익|손익|손실", str(x)[:60])
                                                              and ("출처를 A에서 못 찾음" in str(x) or "3개월 금액이 A에 없음" in str(x)))]
                self.issues.append(f"[셋팅] 표{ti} 손익계산서 이익 줄 {n}칸을 위 구역으로 계산(Ⅲ = Ⅰ − Ⅱ, Ⅵ = Ⅲ + Ⅳ − Ⅴ, Ⅷ = Ⅵ − Ⅶ)")

    def sibling_blank_prior_flow(self):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_BLANK_PRIOR_FLOW", "1") == "0" or getattr(self, "is_annual", None) is True:
            return
        info = self.pool.info
        cs_, ce_, ps_, pe_ = info.get("당기초"), info.get("당기말"), info.get("전기초"), info.get("전기말")
        if not (cs_ and ce_ and ps_ and pe_) or (ce_ - cs_).days >= 300 or (pe_ - ps_).days < 300:
            return
        n_c, tis = 0, []
        for ti, t in enumerate(self.root.iter("TABLE")):
            if self.kind.get(id(t)) not in ("IS", "CF"):
                continue
            g = grid(t)
            pcs = period_columns(g) if g else None
            if not pcs:
                continue
            (ca, cb), (pa, pb) = pcs
            k = 0
            for tr, row in g:
                for c, a, b in row:
                    if a >= pa and b <= pb and c.tag != "TH" and parse_num(text(c)) is not None and text(c).strip() != "":
                        set_cell(c, "")
                        k += 1
            if k:
                n_c += k
                tis.append(ti)
        if n_c:
            self.issues.append(f"[확인] 표{','.join(map(str, tis))} 손익·현금흐름 전기 열 {n_c}칸 비움: 전기 동기간 손익 자료 필요 — 전기 반기 검토보고서 또는 전년 동기 원장"
                               f"(조서 전기 열은 연간 {ps_:%Y.%m.%d}~{pe_:%Y.%m.%d}이라 넣지 않음)")

    def sibling_leak_guard(self):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_LEAK_GUARD", "1") == "0":
            return
        try:
            src = load_dsd(self.prior_path)[1]
        except Exception:
            return
        big = lambda v: v is not None and abs(v) >= 10000
        foreign = set()
        for t in src.iter("TABLE"):
            for c in t.iter():
                if c.tag in ("TD", "TE", "TH", "TU"):
                    v = parse_num(text(c))
                    if big(v):
                        foreign.add(abs(v).quantize(Decimal(1)))
        mine = set()
        for p in self.pool.pairs:
            for v in (p.get("cur"), p.get("prev")):
                if v is None:
                    continue
                v = abs(Decimal(v))
                mine.add(v.quantize(Decimal(1)))
                mine.add((v / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP"))
        hits = {}
        for ti, t in enumerate(self.root.iter("TABLE")):
            for c in t.iter():
                if c.tag not in ("TD", "TE", "TU"):
                    continue
                v = parse_num(text(c))
                if big(v) and abs(v).quantize(Decimal(1)) in foreign and abs(v).quantize(Decimal(1)) not in mine:
                    hits.setdefault(ti, []).append(text(c).strip())
                    set_cell(c, "")
        for ti, vs in hits.items():
            self.issues.append(f"[확인] 표{ti} 서식 SPC 숫자 {len(vs)}칸이 남아 비움(이 SPC A에 없는 값: {', '.join(vs[:3])}{' 외' if len(vs) > 3 else ''}) - 이 SPC 값 입력")

    def _kept_is_a_prev(self, label, v, unit):
        ""
        if os.environ.get("SPC_KEPT_PREV_OK", "1") == "0" or v is None or GENERIC.match(str(label).strip()):
            return False
        nl = norm_label(re.sub(r"&cr;", "", str(label)))
        if not nl:
            return False
        for p in self.pool.pairs:
            if p["sheet"] != "BS" or p.get("prev") is None:
                continue
            al = norm_label(p["label"])
            if not al or not (nl == al or (len(al) >= 3 and nl.endswith(al)) or sim(nl, al) >= 0.75):
                continue
            pv = Decimal(p["prev"])
            if unit != 1 and is_won(p):
                pv = (pv / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP")
            if v != 0 and abs(abs(Decimal(v)) - abs(pv)) <= 1:
                return True
        return False

    PARCEL = re.compile(r"(특별시|광역시|특별자치시|도|시)\s*\S+(구|군|시)\s*\S+(동|리|가|읍|면)\d*가?\s*(산\s*)?\d+(-\d+)?")

    def collapse_kept_parcels(self):
        ""
        if os.environ.get("SPC_DSD_PARCEL_ONE", "1") == "0":
            return
        pat = re.compile(r"^\[확인\] 표(\d+) '([^']*)': '[^']*' 출처를 A에서 못 찾아 직전 값 유지$")
        by = {}
        for x in self.issues:
            m = pat.match(str(x))
            if m and self.PARCEL.search(m.group(2)):
                by.setdefault(m.group(1), []).append(x)
        for ti, xs in by.items():
            if len(xs) < 5:
                continue
            first = self.issues.index(xs[0])
            n_par = len({pat.match(x).group(2) for x in xs})
            drop = set(map(id, xs))
            self.issues = [x for x in self.issues if id(x) not in drop]
            self.issues.insert(first, f"[확인] 표{ti} 토지 소재지 명세 {n_par}필지: 면적·공시지가 등 {len(xs)}칸은 A에 없어 직전 보고서 값 그대로 - "
                                      f"취득·처분 여부와 공시지가 기준연도 확인(칸마다 나던 줄을 이 1줄로)")

    @staticmethod
    def _q_cols(g):
        ""
        out = {}
        for ri, (tr, row) in enumerate(g[:3]):
            for cell, a, b in row:
                t = re.sub(r"\s", "", text(cell))
                k = "3m" if "3개월" in t else ("cum" if "누적" in t else None)
                if not k:
                    continue
                per = None
                for tr2, row2 in reversed(g[:ri + 1]):
                    for c2, a2, b2 in row2:
                        if a2 <= a and b <= b2:
                            t2 = text(c2)
                            if CUR.search(t2) and not PRE.search(t2):
                                per = "당"
                            elif PRE.search(t2) and not CUR.search(t2):
                                per = "전"
                    if per:
                        break
                if per and (per, k) not in out:
                    out[(per, k)] = (a, b)
        return out

    def fill_3m(self, tables):
        ""
        if os.environ.get("SPC_FILL_3M", "1") == "0":
            return
        q1 = getattr(self, "q1", False)
        pq = getattr(self, "prevq_dsd", None)
        prev_rows = {}
        if pq and not q1:
            _, pr = load_dsd(pq)
            for t in pr.iter("TABLE"):
                g = grid(t)
                qc = self._q_cols(g)
                if ("당", "cum") not in qc and not period_columns(g):
                    continue
                ca_, cb_ = qc.get(("당", "cum")) or period_columns(g)[0]
                occ = {}
                for tr, row in g:
                    lab = row_label(row, 1)
                    k = lab_key(lab)
                    if not k:
                        continue
                    n = occ.get(k, 0)
                    occ[k] = n + 1
                    vals = [(a - ca_, parse_num(text(c)) if text(c).strip() not in ("-",) else Decimal(0)) for c, a, b in row[1:] if ca_ <= a <= cb_]
                    if any(v is not None for o, v in vals):
                        prev_rows.setdefault((k, n), dict(vals))
        prevA = {}
        pa_src = None
        if not pq and not q1 and os.environ.get("SPC_FILL_3M_PREVA", "1") != "0":

            pa_src = os.environ.get("SPC_PREVQ_A")
            ce = self.pool.info.get("당기말")
            if not pa_src and ce:
                y, m = ce.year, ce.month - 3
                if m <= 0:
                    y, m = y - 1, m + 12
                tag = f"{y % 100:02d}.{m:02d}"
                d0 = os.path.dirname(os.path.dirname(os.path.abspath(self.pool.path)))
                cand = sorted(glob.glob(os.path.join(glob.escape(d0), tag, f"*_A_표준({tag}).xlsx"))) if os.path.isdir(os.path.join(d0, tag)) else []
                pa_src = cand[0] if cand else None
            if pa_src and os.path.exists(pa_src):
                try:
                    pp = Pool(pa_src)
                    for p_ in pp.pairs:
                        if p_["sheet"] == "IS" and p_["cur"] is not None:
                            prevA.setdefault(lab_key(str(p_["label"])), p_["cur"])
                except Exception:
                    prevA = {}
        n_set = 0
        for t in tables:
            g = grid(t)
            qc = self._q_cols(g)
            if ("당", "3m") not in qc or ("당", "cum") not in qc:
                continue
            unit_ = table_unit(tables, tables.index(t)) if t in tables else 1
            (ma, mb), (ua, ub) = qc[("당", "3m")], qc[("당", "cum")]
            occ = {}
            for tr, row in g[2:]:
                lab = row_label(row, 1)
                k = lab_key(lab)
                n = occ.get(k, 0)
                occ[k] = n + 1
                for c, a, b in row[1:]:
                    if not (ma <= a <= mb) or text(c).strip():
                        continue
                    o = a - ma
                    cum_c = next((c2 for c2, a2, b2 in row[1:] if a2 == ua + o), None)
                    cum = parse_num(text(cum_c)) if cum_c is not None else None
                    if cum is None and cum_c is not None and text(cum_c).strip() == "-":
                        cum = Decimal(0)
                    if cum is None:
                        continue
                    if q1:
                        v = cum
                    else:
                        pv = prev_rows.get((k, n), {}).get(o)
                        if pv is None and prevA and k in prevA:
                            pv = Decimal(str(prevA[k])) / unit_ if unit_ != 1 else Decimal(str(prevA[k]))
                            pv = pv.quantize(Decimal(1), rounding="ROUND_HALF_UP")
                        if pv is None:
                            continue
                        v = Decimal(cum) - Decimal(pv)
                    set_cell(c, fmt_num(v) if v else "-")
                    n_set += 1
        if n_set:
            self.issues.append(f"[채움] 3개월 칸 {n_set}개 = 당기 누적 − 직전 분기 누적({os.path.basename(pq) if pq else (os.path.basename(pa_src) + ' 손익') if prevA else '1분기: 누적과 같음'}) - 확인")

    def recent_labels(self, tables):
        ""
        rp = getattr(self, "recent_dsd", None)
        if not rp or os.environ.get("SPC_RECENT_LABELS", "1") == "0":
            return
        _, rr = load_dsd(rp)
        ALT = re.compile(r"\s*\((?!\s*주석)[^()]*\)")
        base = lambda l: re.sub(r"\s|&cr;", "", ALT.sub("", re.sub(r"^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩIVX]+\.|^\d+\.|^[가-하]\.", "", l.strip())))
        rec = {}
        for t in rr.iter("TABLE"):
            for tr in t.iter("TR"):
                cs = cells(tr)
                if cs:
                    l = text(cs[0]).strip()
                    if l:
                        rec.setdefault(base(l), []).append(l)
        n = 0
        for t in tables:
            if self.kind.get(id(t)) not in ("BS", "IS", "CF"):
                continue
            for tr in t.iter("TR"):
                cs = cells(tr)
                if not cs:
                    continue
                l = text(cs[0]).strip()
                alts = [m for m in ALT.findall(l)]
                if not alts or re.search(r"잉여금|결손금|손익|이익|손실", l):
                    continue
                b = base(l)
                rs = rec.get(b) or []
                if rs and all(not ALT.search(r) for r in rs):
                    nl = l
                    for a in alts:
                        nl = nl.replace(a, "", 1)
                    if nl != l:
                        set_cell(cs[0], nl)
                        n += 1
        if n:
            self.issues.append(f"[이름] 본표 줄 이름 {n}개: 최근 보고서({os.path.basename(rp)[:40]}) 표기대로 괄호 병기 뺌")

    def sibling_bond_table(self, tables):
        ""
        sd = getattr(self, "spc_dir", None)
        if not self.sibling or not sd:
            return
        try:
            import contract_parse
            bonds = contract_parse.bond_terms(sd)
        except Exception:
            return
        bonds = [b for b in bonds if b.get("발행금액") and b.get("발행일")]
        if not bonds:
            return
        tag = lambda b: (re.search(r"\d+-\d+", b["파일"]) or re.search(r"(\d+)", str(b.get("회차") or ""))).group(0) if (re.search(r"\d+-\d+", b["파일"]) or b.get("회차")) else ""
        uniq = {}
        for b in sorted(bonds, key=lambda b: tag(b)):
            uniq.setdefault((tag(b), b["발행금액"]), b)
        bonds = list(uniq.values())
        info = self.pool.info
        pe = info.get("전기말")
        for t in tables:
            trs = list(t.iter("TR"))
            if not trs:
                continue
            head = [re.sub(r"\s", "", text(c)) for c in cells(trs[0])]
            if not all(k in head for k in ("종류", "발행일", "만기일", "이자율")):
                continue
            data = [tr for tr in trs[1:] if any(re.match(r"^\d{4}-\d\d-\d\d$", text(c).strip()) for c in cells(tr))]
            if not data:
                continue
            tr0 = data[0]
            parent = self._parent(t, tr0)
            pos = list(parent).index(tr0)
            for tr in data[1:]:
                self._parent(t, tr).remove(tr)
            parent.remove(tr0)
            n = len(bonds)
            unit = table_unit(tables, tables.index(t))
            for k, b in enumerate(bonds):
                new = copy.deepcopy(tr0)
                cs = cells(new)
                if k == 0:
                    if cs[0].get("ROWSPAN"):
                        cs[0].set("ROWSPAN", str(n + max(0, int(cs[0].get("ROWSPAN")) - 1)))
                    off = 0
                else:
                    new.remove(cs[0]) if cs[0] in list(new) else None
                    cs = cells(new)
                    off = -1
                def col(name, off=off):
                    alias = {"당기말": r"^당(반|분)?기말$", "전기말": r"^전(반|분)?기말$"}.get(name)
                    js = [j for j, h in enumerate(head) if h == name or (alias and re.match(alias, h))]
                    if not js:
                        return None
                    j = js[0] + off
                    return j if 0 <= j < len(cs) else None
                put_ = lambda name, v: (set_cell(cs[col(name)], v) if col(name) is not None else None)
                vals = {"종류": f"제{tag(b)}회" if tag(b) else (text(cs[col('종류')]) if col('종류') is not None else ""),
                        "발행일": b["발행일"], "만기일": b.get("만기일") or "",
                        "이자율": f"{b['표면이율'] * 100:.2f}%" if b.get("표면이율") else (text(cs[col('이자율')]) if col('이자율') is not None else "")}
                for nm_, v in vals.items():
                    put_(nm_, v)
                face = Decimal(b["발행금액"]) / (1000 if unit == 1000 else 1)
                put_("당기말", fmt_num(face))
                if col("전기말") is not None:
                    iss = dt.date.fromisoformat(b["발행일"])
                    put_("전기말", fmt_num(face) if pe and iss <= pe else "-")
                parent.insert(pos + k, new)
            self.issues.append(f"[셋팅] 사채 명세 표: 이 SPC 사채 인수계약서 {n}건으로 다시 채움(종류·발행일·만기·이율·액면) - 확인")
            break

    def sibling_bond_face_tables(self, tables):
        ""
        sd = getattr(self, "spc_dir", None)
        if not self.sibling or not sd or os.environ.get("SPC_SIB_BOND_FACE", "1") == "0":
            return
        H = lambda tr: [re.sub(r"\s|&cr;", "", text(c)) for c in cells(tr)]
        cand = []
        for t in tables:
            trs = list(t.iter("TR"))
            hi = next((k for k, tr in enumerate(trs[:3]) if {"종류", "발행일", "만기일"} <= set(H(tr))), None)
            if hi is None:
                continue
            hd = H(trs[hi])
            if not any("이자율" in h for h in hd) or not any(re.search(r"액면", h) for h in hd) \
                    or any(re.match(r"^(당|전)(반|분)?기말$", h) for h in hd):
                continue
            cand.append((t, trs, hi, hd))
        if not cand:
            return
        try:
            import contract_parse
            bonds = [b for b in contract_parse.bond_terms(sd) if b.get("발행금액") and b.get("발행일")]
        except Exception:
            bonds = []
        if not bonds:
            self.issues.append(f"[확인] 사채 명세 표 {len(cand)}개: 이 SPC 사채 인수계약서를 못 읽어 서식 SPC 회차 값을 비운 채 둠 - 회차 명세 입력")
            return
        tag = lambda b: (re.search(r"\d+-\d+", b["파일"]) or re.search(r"(\d+)", str(b.get("회차") or ""))).group(0) \
            if (re.search(r"\d+-\d+", b["파일"]) or b.get("회차")) else ""
        uniq = {}
        for b in sorted(bonds, key=lambda b: (b["발행일"], tag(b))):
            uniq.setdefault((tag(b), b["발행금액"]), b)
        bonds = list(uniq.values())
        info = self.pool.info
        dates = [info.get("당기말"), info.get("전기말")]
        D_ = lambda v: dt.date.fromisoformat(str(v)[:10]) if v else None
        bs_ = {}
        for p in self.pool.pairs:
            if p["sheet"] == "BS":
                bs_.setdefault(norm_label(p["label"]), p)
        face_a = next((p for k, p in bs_.items() if re.fullmatch(r"(유동화)?사채", k)), None)
        disc_a = next((p for k, p in bs_.items() if re.fullmatch(r"(유동화)?사채할인발행차금", k)), None)
        for n_, (t, trs, hi, hd) in enumerate(cand[:2]):
            ti = tables.index(t)
            unit = table_unit(tables, ti)
            day = dates[n_] if n_ < len(dates) else None
            if not day:
                continue
            day = D_(day.isoformat() if hasattr(day, "isoformat") else day)
            live = [b for b in bonds if D_(b["발행일"]) <= day and (not b.get("만기일") or D_(b["만기일"]) > day)]
            body = trs[hi + 1:]
            tot = next((tr for tr in body if re.match(r"^합\s*계$", text(cells(tr)[0]).strip())), None)
            data = [tr for tr in body if tr is not tot and any(re.match(r"^\d{4}-\d\d-\d\d$", text(c).strip()) for c in cells(tr))]
            if not data:
                continue
            tr0 = data[0]
            parent = self._parent(t, tr0)
            pos = list(parent).index(tr0)
            c0 = cells(tr0)
            span = [j for j, c in enumerate(c0) if int(c.get("ROWSPAN") or 1) > 1]
            for tr in data:
                self._parent(t, tr).remove(tr)
            j_ = lambda pat: next((j for j, h in enumerate(hd) if re.search(pat, h)), None)
            J = {"종류": j_(r"^종류$"), "발행일": j_(r"^발행일$"), "만기일": j_(r"^만기일$"), "이자율": j_(r"이자율"),
                 "액면": j_(r"액면"), "할인": j_(r"할인"), "장부": j_(r"장부"), "지급": j_(r"^이자지급$")}
            sc_ = 1000 if unit == 1000 else 1
            fsum = Decimal(0)
            for k, b in enumerate(live):
                new = copy.deepcopy(tr0)
                cs = cells(new)
                if k == 0:
                    for j in span:
                        cs[j].set("ROWSPAN", str(max(1, len(live))))
                else:
                    for j in sorted(span, reverse=True):
                        new.remove(cs[j]) if cs[j] in list(new) else None
                    cs = cells(new)
                def put(name, v, k=k):
                    j = J.get(name)
                    if j is None or (k > 0 and j in span):
                        return
                    j2 = j - (sum(1 for x in span if x < j) if k > 0 else 0)
                    if 0 <= j2 < len(cs):
                        set_cell(cs[j2], v)
                face = (Decimal(b["발행금액"]) / sc_).quantize(Decimal(1), rounding="ROUND_HALF_UP")
                fsum += face
                put("종류", f"제{tag(b)}회" if tag(b) else "")
                put("발행일", b["발행일"])
                put("만기일", b.get("만기일") or "")
                put("이자율", f"{b['표면이율'] * 100:.3f}" if b.get("표면이율") else "")
                put("액면", fmt_num(face))
                if b.get("이자주기_개월"):
                    put("지급", f"{int(b['이자주기_개월'])}개월후급")
                put("할인", "")
                put("장부", "")
                parent.insert(pos + k, new)
            if tot is not None:
                ct = cells(tot)
                off = len(hd) - len(ct)
                def tput(name, v):
                    j = J.get(name)
                    if j is not None and 0 <= j - off < len(ct):
                        set_cell(ct[j - off], v)
                tput("액면", fmt_num(fsum))
                dsrc = (disc_a["cur"] if n_ == 0 else disc_a["prev"]) if disc_a else None
                if dsrc is not None:
                    dv = (abs(Decimal(dsrc)) / sc_).quantize(Decimal(1), rounding="ROUND_HALF_UP")
                    tput("할인", f"({fmt_num(dv)})" if dv else "-")
                    tput("장부", fmt_num(fsum - dv))
            pat = f"[확인] 표{ti} '"
            dropped = [x for x in self.issues if x.startswith(pat) or ("] 표%d '" % ti in x and "서식 SPC 값" in x)]
            self.issues = [x for x in self.issues if x not in dropped]
            chk = ""
            if face_a is not None:
                fa = face_a["cur"] if n_ == 0 else face_a["prev"]
                if fa is not None:
                    fa = (abs(Decimal(fa)) / sc_).quantize(Decimal(1), rounding="ROUND_HALF_UP")
                    chk = f" · 액면 합 {fmt_num(fsum)} {'= A 사채' if abs(fa - fsum) <= 1 else '≠ A 사채 ' + fmt_num(fa) + ' - 상환·발행 확인'}"
            self.issues.append(f"[확인] 표{ti} 사채 명세({'당기말' if n_ == 0 else '전기말'} {day:%Y-%m-%d}): 서식 SPC 회차 {len(data)}줄을 빼고 "
                               f"이 SPC 사채 인수계약서 {len(live)}회차로 다시 짬{chk} - 회차별 할인차금·장부가액 입력(서식 지움 줄 {len(dropped)}개를 이 1줄로)")

    def movement_from_bs(self, tables):
        ""
        if os.environ.get("SPC_MOVE_FROM_BS", "1") == "0":
            return
        bs = {}
        for p in self.pool.pairs:
            if p["sheet"] == "BS" and p.get("col", 0) == 0:
                bs.setdefault(norm_label(p["label"]), p)
        nz = lambda c: text(c).strip() in ("", "-", "0")
        for ti, t in enumerate(tables):
            g = grid(t)
            if not g or len(g) < 4:
                continue
            hi = next((k for k, (tr, row) in enumerate(g[:3]) if re.sub(r"\s", "", row_label(row, 99)).startswith("구분")), None)
            if hi is None:
                continue
            hdr = [(re.sub(r"\s", "", text(c)), a) for c, a, b in g[hi][1]]
            cols = {}
            for h, a in hdr[1:]:
                if re.fullmatch(r"합계", h):
                    cols[a] = "합계"
                elif re.fullmatch(r"토지|건설중인자산|용지", h) and norm_label(h) in bs:
                    cols[a] = bs[norm_label(h)]
                else:
                    cols = None
                    break
            if not cols or not any(v != "합계" for v in cols.values()):
                continue
            kind = {}
            for k, (tr, row) in enumerate(g[hi + 1:], hi + 1):
                lab = re.sub(r"\s", "", row_label(row, 1))
                if re.fullmatch(r"당(반|분)?기초", lab):
                    kind[k] = "기초"
                elif re.fullmatch(r"당(반|분)?기(중)?취득", lab):
                    kind[k] = "취득"
                elif re.fullmatch(r"당(반|분)?기말", lab):
                    kind[k] = "기말"
                elif lab == "취득원가":
                    kind[k] = "원가"
                elif re.search(r"감가상각|상각누계액|손상", lab):
                    if not all(nz(c) for c, a, b in row[1:]):
                        kind = None
                        break
                elif re.search(r"전기|처분|대체", lab):
                    kind = None
                    break
            if not kind or not {"기초", "기말"} <= set(kind.values()):
                continue
            unit = table_unit(tables, ti)
            cv = lambda p, v: (Decimal(v or 0) / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP") if unit != 1 and is_won(p) else Decimal(v or 0)
            val = {}
            for a, p in cols.items():
                if p == "합계":
                    continue
                o, c_ = cv(p, p["prev"]), cv(p, p["cur"])
                val[a] = {"기초": o, "기말": c_, "원가": c_, "취득": c_ - o}
            if self.annual is not None:
                hdr_ = tuple(h for h, a in hdr[1:])
                src_ = next((x for x in (self._move_shape(t2, "당") for t2 in self.annual.iter("TABLE")) if x and x[0] == hdr_), None)
                if src_:
                    for j, (h, a) in enumerate(hdr[1:]):
                        if a in val and j < len(src_[1]["기말"]):
                            v_ = parse_num(text(src_[1]["기말"][j]))
                            if v_ is not None and abs(Decimal(v_) - val[a]["기초"]) <= 1:
                                val[a]["기초"] = Decimal(v_)
                                val[a]["취득"] = val[a]["기말"] - val[a]["기초"]
            if any(v["취득"] < 0 for v in val.values()):
                continue
            for k, kd in kind.items():
                for c, a, b in g[k][1][1:]:
                    if a in val:
                        set_cell(c, fmt_num(val[a][kd]))
                    elif cols.get(a) == "합계":
                        set_cell(c, fmt_num(sum(v[kd] for v in val.values())))
            pat = f"[확인] 표{ti} '"
            n0 = len(self.issues)
            self.issues = [x for x in self.issues if not (str(x).startswith(pat) and "직전 값 유지" in str(x))]
            self.issues.append(f"[셋팅] 표{ti} 유형자산 변동표(당기): A 재무상태표로 채움(기초 = 전기말, 기말·취득원가 = 당기말, 취득 = 차이)"
                               f" - 직전 값 유지 줄 {n0 - len(self.issues) + 1}개 없앰")

    @staticmethod
    def _move_shape(t, pre):
        g = grid(t)
        if not g or len(g) < 4:
            return None
        hi = next((k for k, (tr, row) in enumerate(g[:3]) if re.sub(r"\s", "", row_label(row, 99)).startswith("구분")), None)
        if hi is None:
            return None
        hdr = tuple(re.sub(r"\s", "", text(c)) for c, a, b in g[hi][1][1:])
        if not hdr or not all(re.fullmatch(r"토지|건설중인자산|용지|합계", h) for h in hdr):
            return None
        rows = {}
        for tr, row in g[hi + 1:]:
            lab = re.sub(r"\s", "", row_label(row, 1))
            m = re.fullmatch(pre + r"(반|분)?기(초|중?취득|말)", lab)
            k = ("기초" if m.group(2) == "초" else "기말" if m.group(2) == "말" else "취득") if m else ("원가" if lab == "취득원가" else None)
            if k:
                rows[k] = [c for c, a, b in row[1:]]
            elif re.search(r"감가상각|상각누계액|손상", lab) and not all(text(c).strip() in ("", "-", "0") for c, a, b in row[1:]):
                return None
        return (hdr, rows) if {"기초", "기말"} <= set(rows) else None

    def movement_prior_from_annual(self, tables):
        ""
        if self.annual is None or os.environ.get("SPC_MOVE_PRIOR_ANNUAL", "1") == "0":
            return
        bs = {}
        for p in self.pool.pairs:
            if p["sheet"] == "BS" and p.get("col", 0) == 0:
                bs.setdefault(norm_label(p["label"]), p)
        ann = [x for x in (self._move_shape(t, "당") for t in self.annual.iter("TABLE")) if x]
        if not ann:
            return
        for ti, t in enumerate(tables):
            cur = self._move_shape(t, "전")
            if not cur:
                continue
            src = next((x for x in ann if x[0] == cur[0]), None)
            if not src:
                continue
            unit = table_unit(tables, ti)
            ok = True
            for j, h in enumerate(src[0]):
                p = bs.get(norm_label(h))
                if p is None or h == "합계":
                    continue
                v = parse_num(text(src[1]["기말"][j])) if j < len(src[1]["기말"]) else None
                pv = Decimal(p["prev"] or 0)
                pv = (pv / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP") if unit != 1 and is_won(p) else pv
                if v is None or abs(Decimal(v) - pv) > 1:
                    ok = False
            if not ok:
                continue
            for k, cs in cur[1].items():
                for j, c in enumerate(cs):
                    if k in src[1] and j < len(src[1][k]):
                        set_cell(c, text(src[1][k][j]).strip() or "-")
            pat = f"[확인] 표{ti} '"
            n0 = len(self.issues)
            self.issues = [x for x in self.issues if not (str(x).startswith(pat) and "직전 값 유지" in str(x))]
            self.issues.append(f"[셋팅] 표{ti} 유형자산 변동표(전기): 직전 연차 보고서 당기 변동표 값으로 바꿈(연차 기말 = A 전기말 확인) - 직전 값 유지 줄 {n0 - len(self.issues)}개 없앰")

    def _indirect_line(self, lab, unit):
        ""
        name = re.sub(r"^[가-하]\.\s*", "", lab).strip()
        conv = lambda p, v: (lambda d: d / 1000 if unit != 1 and is_won(p) else d)(Decimal(str(v or 0)))
        m = re.match(r"(.+?)의?\s*(감소\s*\(\s*증가\s*\)|증가\s*\(\s*감소\s*\))$", name)
        if not m and re.search(r"할인발행차금\s*상각", name) and os.environ.get("SPC_DISC_AMORT_BS", "1") != "0":

            ds = [p for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0 and "할인발행차금" in str(p["label"])
                  and not re.match(r"^\s*[ⅠⅡⅢⅣⅤ]", str(p["label"]))]
            if ds:
                tot = sum((Decimal(str(conv(p, abs(Decimal(str(p["prev"] or 0))) - abs(Decimal(str(p["cur"] or 0)))))) for p in ds), Decimal(0))
                if tot > 0:
                    return tot.quantize(Decimal(1), rounding="ROUND_HALF_UP")
        if not m:
            ps = [p for p in self.pool.pairs if p["sheet"] == "IS" and p.get("col", 0) == 0 and sim(name, p["label"]) >= 0.9 and p["cur"]]
            return (conv(ps[0], ps[0]["cur"])).quantize(Decimal(1), rounding="ROUND_HALF_UP") if ps else None
        acct, asset = m.group(1).strip(), m.group(2).startswith("감소")
        ps = [p for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0 and sim(acct, p["label"]) >= 0.9]
        if not ps:
            return None
        p = ps[0]
        d = conv(p, (p["cur"] or 0) - (p["prev"] or 0))
        if re.search(r"사채$", acct):
            for q in self.pool.pairs:
                if q["sheet"] == "BS" and q.get("col", 0) == 0 and re.sub(r"\s", "", str(q["label"])) == "사채할인발행차금":
                    dq = conv(q, (q["cur"] or 0) - (q["prev"] or 0))
                    d += -abs(dq) if dq and (q["cur"] or 0) >= 0 and abs(q["cur"] or 0) > abs(q["prev"] or 0) else dq
                    break
        return (-d if asset else d).quantize(Decimal(1), rounding="ROUND_HALF_UP")

    KOR = "가나다라마바사아자차카타파하"

    def _a_sections(self, sh):
        ""
        self._cf_net = getattr(self, "_cf_net", {})
        P = sorted((p for p in self.pool.pairs if p["sheet"] == sh and p.get("col", 0) == 0), key=lambda p: p["row"])
        out = []
        if sh == "CF":
            for p in P:
                lab = re.sub(r"\s+", " ", str(p["label"])).strip()
                if re.match(r"^\d+\.", lab):
                    out.append((re.sub(r"[\s\d.]", "", lab), []))
                elif re.match(r"^[가-하]\.", lab) and out and p["cur"]:
                    nm = re.sub(r"^[가-하]\.\s*", "", lab)
                    sec = out[-1][0]
                    if re.match(r"기타$" if os.environ.get("SPC_CF_TAX_NET", "0") == "0" else r"기타$|법인세의?납부$", re.sub(r"\s", "", nm)) and "영업활동" in sec:
                        self._cf_net[("유입" in sec, re.sub(r"\s", "", nm))] = p["cur"]
                        continue
                    out[-1][1].append(nm)
        else:
            grp = {"영업수익": range(500, 600), "영업비용": range(600, 700), "영업외수익": (701, 703, 705, 707, 709),
                   "영업외비용": (702, 704, 706, 708, 710)}
            for k, rg in grp.items():
                out.append((k, [str(p["label"]).strip() for p in P if (p.get("code") or 0) in rg and p["cur"]]))
        return out

    def drop_prior_flow(self, tables):
        ""
        info = self.pool.info
        cs_, ps_ = info.get("당기초"), info.get("전기초")
        ce_ = info.get("당기말")
        if not (cs_ and ps_ and ce_):
            return
        interim = (ce_ - cs_).days < 300
        bn_ = os.path.basename(str(getattr(self, "prior_path", "") or ""))
        annual_ = interim and os.environ.get("SPC_SHORT_FY_ANNUAL", "1") != "0" and (getattr(self, "is_annual", None) is True or (getattr(self, "is_annual", None) is None and re.search(r"감사보고서|사업보고서", bn_) and not re.search(r"반\s*기|분\s*기|검토", bn_)))

        if not interim:
            return
        comp_start = dt.date(cs_.year - 1, cs_.month, cs_.day)
        if ps_ <= comp_start:
            return
        n_t = 0
        for t in tables:
            g = grid(t)
            if not g or self.kind.get(id(t)) == "BS":
                continue
            hdr = " ".join(text(c) for tr, row in g[:2] for c, a, b in row)
            if self._is_equity(g):

                rows_ = [tr for tr, row in g[1:]]
                k4 = next((k for k, tr in enumerate(rows_) if re.match(r"^\s*Ⅳ\.", text(cells(tr)[0]) if cells(tr) else "")), None)
                if k4 is None:
                    continue
                par = self._parent(t, rows_[0])
                for tr in rows_[:k4]:
                    par.remove(tr)
                R = {"Ⅳ": "Ⅰ", "Ⅴ": "Ⅱ", "Ⅵ": "Ⅲ"}
                for tr in rows_[k4:]:
                    c0 = cells(tr)[0]
                    l = text(c0)
                    l2 = re.sub(r"^(\s*)([ⅣⅤⅥ])\.", lambda m: m.group(1) + R[m.group(2)] + ".", l, count=1)
                    if not annual_:
                        l2 = re.sub(r"\(\s*당기초\s*\)", "(당반기초)", re.sub(r"\(\s*당기말\s*\)", "(당반기말)", l2))
                    if l2 != l:
                        set_cell(c0, l2)
                n_t += 1
                continue
            if re.search(r"전\s*기\s*말|기\s*초|기\s*말", hdr) and not re.search(r"전\s*반\s*기(?!\s*말)|전\s*\)\s*기\s*반\s*기", hdr):
                continue
            pcs = period_columns(g)
            if not pcs:
                continue
            (ca, cb), (pa, pb) = pcs
            if not re.search(r"반\s*기|분\s*기", hdr) and self.kind.get(id(t)) not in ("IS", "CF"):
                continue
            for tr, row in g:
                for c, a, b in row:
                    if pa <= a and b <= pb and c in list(tr):
                        tr.remove(c)
            n_t += 1
        if n_t:
            self.issues.append(f"[비교] 전기가 짧은 제1기라 비교할 전반기가 없음 - 기간 표 {n_t}개의 전(반)기 열·자본변동표 전기 묶음을 뺌(확인)")

    def _bs_nonstd(self):
        ""
        want = {111: r"예금|현금", 112: r"법인세", 113: r"선급비용", 120: r"대출채권|유동화", 134: r"지방", 211: r"미지급비용", 221: r"사채"}
        return [p for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0 and p.get("code")
                and isinstance(p["code"], (int, float)) and int(p["code"]) in want and not re.search(want[int(p["code"])], str(p["label"]))]

    def sibling_bs(self, tables):
        ""
        t = self._statement_table(tables, "BS")
        if t is None or "BS" not in self.pool.wb.sheetnames:
            return
        ws = self.pool.wb["BS"]
        R = list(ws.iter_rows(values_only=True))
        ROM = re.compile(r"^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.$")
        marks = []
        for i, r in enumerate(R, 1):
            vals = [x for x in r[:4] if isinstance(x, str) and x.strip()]
            if not vals:
                continue
            k = re.sub(r"\s", "", vals[0])
            if k in ("자산", "부채", "자본"):
                marks.append((i, "grp", k))
            elif ROM.match(k) and len(vals) > 1:
                marks.append((i, "sec", re.sub(r"\s", "", vals[1])))
            elif re.fullmatch(r"(자산|부채|자본)총계|부채(와|및)자본총계", k):
                marks.append((i, "tot", k))
        if not any(m[1] == "sec" for m in marks):
            return
        pairs = {p["row"]: p for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0 and p.get("code")}
        if os.environ.get("SPC_SIB_BS_STDCODE", "1") != "0" and len(pairs) < 3:
            self.issues.append("[확인] 첫 보고서 재무상태표 다시 짜기 건너뜀 - A 재무상태표에 계정 코드 줄이 없음(서식 줄 그대로, 값은 이름 추적)")
            return
        if os.environ.get("SPC_SIB_BS_STDCODE", "1") != "0":
            bad = self._bs_nonstd()
            if bad:
                eg = ", ".join(str(int(p["code"])) + " " + str(p["label"]) for p in bad[:3])
                self.issues.append("[확인] 첫 보고서 재무상태표 다시 짜기 건너뜀 - A 계정 코드가 표준 코드표와 다름(" + eg + ")")
                return
        def items(r0, r1):
            out = []
            for rr in range(r0 + 1, r1):
                p = pairs.get(rr)
                if p and (p["cur"] or p["prev"]):
                    out.append(p)
            return out
        CASH = {111, 118}
        groups = []
        for j, (i, kind, nm) in enumerate(marks):
            if kind == "grp":
                groups.append((nm, []))
            elif kind == "sec" and groups:
                nxt = next((m[0] for m in marks[j + 1:]), len(R) + 1)
                its = items(i, nxt)
                rows_ = []
                for p in its:
                    c = int(p["code"])
                    lab = str(p["label"]).strip()
                    if c in CASH:
                        lab = "현금및현금성자산"
                    if c == 134:
                        tgt = next((x for x in rows_ if x[0] == "선급법인세"), None)
                        if tgt is not None:
                            tgt[1] += p["cur"] or 0
                            tgt[2] += p["prev"] or 0
                            continue
                        lab = "선급법인세"
                    hit = next((x for x in rows_ if x[0] == lab), None)
                    if hit is not None:
                        hit[1] += p["cur"] or 0
                        hit[2] += p["prev"] or 0
                        continue
                    contra = bool(re.search(r"충당금|할인발행차금|현재가치할인차금|감가상각누계액", lab))
                    rows_.append([lab, Decimal(p["cur"] or 0), Decimal(p["prev"] or 0), contra])
                if groups[-1][0] == "자본" and re.search(r"이익잉여금", nm):
                    tot_c = sum(x[1] for x in rows_)
                    if tot_c < 0 or (not tot_c and sum(x[2] for x in rows_) < 0):
                        nm = "결손금"
                        rows_ = [["미처리결손금", -x[1], -x[2], False] for x in rows_]
                if any(x[1] or x[2] for x in rows_):
                    groups[-1][1].append((nm, rows_))
        if not groups or sum(len(r_) for g_, secs in groups for n_, r_ in secs) < 2:
            if groups:
                self.issues.append("[확인] 첫 보고서 재무상태표 다시 짜기 건너뜀 - A에서 금액 있는 계정 줄을 못 읽음")
            return
        if os.environ.get("SPC_PREPAID_ORDER", "1") != "0":
            for gname, secs in groups:
                for sname, rows_ in secs:
                    ix = {x[0]: n for n, x in enumerate(rows_)}
                    if "선급법인세" in ix and "선급비용" in ix and ix["선급법인세"] < ix["선급비용"]:
                        rows_.insert(ix["선급비용"], rows_.pop(ix["선급법인세"]))
        g = grid(t)
        trs = [tr for tr, row in g]
        lab_of = lambda tr: re.sub(r"\s", "", text(cells(tr)[0])) if cells(tr) else ""
        first_grp = next((k for k, tr in enumerate(trs) if lab_of(tr) in ("자산",)), None)
        sec_m = next((tr for tr in trs if re.match(r"^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.", lab_of(tr)) and len(cells(tr)) >= 5), None)
        item_m = next((tr for tr in trs if re.match(r"^\d+\.", lab_of(tr)) and len(cells(tr)) >= 5), None)
        tot_m = next((tr for tr in trs if re.search(r"총계", lab_of(tr)) and len(cells(tr)) >= 5), None)
        if first_grp is None or sec_m is None or item_m is None or tot_m is None:
            return
        grp_m = trs[first_grp]
        last_tot = next((tr for tr in reversed(trs) if re.search(r"부채(와|및)자본총계", lab_of(tr))), None)
        tpl_grp = {lab_of(tr): text(cells(tr)[0]) for tr in trs if lab_of(tr) in ("자산", "부채", "자본")}
        tpl_tot = {lab_of(tr): text(cells(tr)[0]) for tr in trs if re.fullmatch(r"(자산|부채|자본)총계", lab_of(tr))}
        par = self._parent(t, grp_m)
        for tr in trs[first_grp:]:
            if tr in list(par):
                par.remove(tr)
        f = lambda v: fmt_num(v) if v else "-"
        def put(model, label, vals):
            nt = copy.deepcopy(model)
            cs = cells(nt)
            set_cell(cs[0], label)
            for c, v in zip(cs[1:], vals):
                set_cell(c, v)
            par.append(nt)
        ROMS = "ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ"
        tot_all = {}
        for gname, secs in groups:
            put(grp_m, tpl_grp.get(gname, " ".join(gname)), ["", "", "", ""])
            gc = gp = Decimal(0)
            for si, (sname, rows_) in enumerate(secs):
                sc, sp = sum(x[1] for x in rows_), sum(x[2] for x in rows_)
                gc += sc if gname != "자본" or sname != "결손금" else -sc
                gp += sp if gname != "자본" or sname != "결손금" else -sp
                put(sec_m, f"{ROMS[si]}. {sname}", ["", f(sc), "", f(sp)])
                n = 0
                for lab, c, pv, contra in rows_:
                    if contra:
                        put(item_m, lab, [f(c), "", f(pv), ""])
                    else:
                        n += 1
                        put(item_m, f"{n}. {lab}", [f(c), "", f(pv), ""])
            tot_all[gname] = (gc, gp)
            put(tot_m, tpl_tot.get(gname + "총계", " ".join(gname + "총계")), ["", f(gc), "", f(gp)])
        if last_tot is not None:
            lc = sum(tot_all.get(k, (0, 0))[0] for k in ("부채", "자본"))
            lp = sum(tot_all.get(k, (0, 0))[1] for k in ("부채", "자본"))
            put(last_tot, text(cells(last_tot)[0]), ["", f(lc), "", f(lp)])
        self.issues.append("[셋팅] 첫 보고서 재무상태표 본문을 이 법인 A 구역·계정으로 다시 짬(금액 있는 계정만, 주석 번호는 넣지 않음 - 확인)")

    def sibling_maturity(self, tables):
        ""
        bp = getattr(self, "b_path", None)
        if not self.sibling or not bp or not os.path.exists(bp) or os.environ.get("SPC_SIB_MATURITY", "1") == "0":
            return
        ce = self.pool.info.get("당기말")
        try:
            wb = openpyxl.load_workbook(bp, read_only=True, data_only=True)
            ws = wb["자금판_명세"]
            R = list(ws.iter_rows(values_only=True))
            wb.close()
        except Exception:
            return
        h = next((k for k, r in enumerate(R) if r and "금액구분" in [str(x or "").strip() for x in r]), None)
        if h is None or not ce:
            return
        H = [str(x or "").strip() for x in R[h]]
        ix = {k: H.index(k) for k in ("유출입", "금액구분", "거래일", "거래금액", "표준계정", "상태") if k in H}
        if len(ix) < 6:
            return
        sched = {"자산": {}, "사채": {}}
        for r in R[h + 1:]:
            g_ = lambda k: r[ix[k]] if ix[k] < len(r) else None
            d_, v, c = g_("거래일"), g_("거래금액"), g_("표준계정")
            if g_("금액구분") != "원금" or g_("상태") != "예정" or not isinstance(d_, dt.datetime) or d_.date() <= ce \
                    or not isinstance(v, (int, float)) or not isinstance(c, (int, float)):
                continue
            k = "자산" if int(c) in (120, 121) and g_("유출입") == "유입" else "사채" if int(c) in (220, 221, 226, 236) and g_("유출입") == "유출" else None
            if k:
                sched[k][d_.year] = sched[k].get(d_.year, 0) + Decimal(str(v))
        par = {c: p for p in self.root.iter() for c in p}
        done = 0
        for ti, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 2 or len(cells(trs[0])) != 2:
                continue
            hd = [re.sub(r"\s", "", text(c)) for c in cells(trs[0])]
            if hd[0] not in ("연도", "기간", "구분") or hd[1] != "금액":
                continue
            lt = lead_text(par, t)[-120:]
            if "상환계획" not in lt:
                continue
            kind = "사채" if re.search(r"사채[^.]*상환계획", lt) else "자산" if re.search(r"(유동화자산|대출채권)[^.]*상환계획", lt) else None
            sc = sched.get(kind) if kind else None
            if not sc:
                continue
            unit = table_unit(tables, ti)
            body = [tr for tr in trs[1:] if not re.search(r"합\s*계|소\s*계|^계$", text(cells(tr)[0]).strip())]
            tot = next((tr for tr in trs[1:] if tr not in body), None)
            if not body:
                continue
            p_ = self._parent(t, body[0])
            pos = list(p_).index(body[0])
            for tr in body:
                self._parent(t, tr).remove(tr)
            q = lambda v: (Decimal(v) / unit).quantize(Decimal(1), rounding="ROUND_HALF_UP")
            for k_, y in enumerate(sorted(sc)):
                nt = copy.deepcopy(body[0])
                set_cell(cells(nt)[0], f"{y}년")
                set_cell(cells(nt)[1], fmt_num(q(sc[y])))
                p_.insert(pos + k_, nt)
            if tot is not None:
                set_cell(cells(tot)[1], fmt_num(sum(q(v) for v in sc.values())))
            done += 1
        if done:
            self.issues.append(f"[셋팅] 첫 보고서 상환계획 표 {done}개를 B 자금판 예정 원금(연도별)으로 다시 씀 - 확인")

    def sibling_movement(self, tables):
        ""
        if os.environ.get("SPC_SIB_MOVE", "1") == "0" or "분개" not in self.pool.wb.sheetnames:
            return
        general = not self.sibling
        d0, d1 = self.pool.info.get("당기초"), self.pool.info.get("당기말")
        if not (d0 and d1):
            return
        mv = {}
        for r in self.pool.wb["분개"].iter_rows(min_row=7, values_only=True):
            if len(r) < 9 or not isinstance(r[1], dt.datetime) or not (d0 <= r[1].date() <= d1):
                continue
            for c, v, side in ((r[2], r[4], 0), (r[6], r[8], 1)):
                if isinstance(c, (int, float)) and isinstance(v, (int, float)):
                    mv.setdefault(int(c), [Decimal(0), Decimal(0)])[side] += Decimal(str(v))
        BS = [p for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0 and isinstance(p.get("code"), (int, float))
              and 100 <= int(p["code"]) < 300 and not re.search(r"충당금|할인|차금|누계", str(p["label"]))]
        done = 0
        for ti, t in enumerate(tables):
            g = grid(t)
            if not g:
                continue
            labs = [re.sub(r"\s", "", row_label(r, 1)) for tr, r in g]
            if not {"기초금액", "증가액", "감소액", "기말금액"} <= set(labs) and not {"기초", "증가", "감소", "기말"} <= set(labs):
                continue
            pcs = period_columns(g)
            col = pcs[0][0] if pcs else 1
            cell = lambda k: next((c for c, a, b in g[k][1][1:] if a <= col <= b), None) or (g[k][1][1][0] if len(g[k][1]) > 1 else None)
            ki = {re.sub(r"금액$|액$", "", l): k for k, l in enumerate(labs)}
            if not all(x in ki for x in ("기초", "증가", "감소", "기말")):
                continue
            unit = table_unit(tables, ti)
            cb, ce_ = cell(ki["기초"]), cell(ki["기말"])
            ci, cd_ = cell(ki["증가"]), cell(ki["감소"])
            if None in (cb, ce_, ci, cd_):
                continue
            if general:
                pv = [parse_num(text(c)) if text(c).strip() not in ("-", "") else Decimal(0) for c in (cb, ci, cd_, ce_)]
                if any(v is None for v in pv) or abs(pv[0]) + abs(pv[1]) - abs(pv[2]) == abs(pv[3]):
                    continue
            elif text(ci).strip() and text(cd_).strip():
                continue
            vb = parse_num(text(cb)) if text(cb).strip() not in ("-", "") else 0
            ve = parse_num(text(ce_))
            if ve is None or vb is None:
                continue
            q = lambda v: (abs(Decimal(str(v or 0))) / unit).quantize(Decimal(1), rounding="ROUND_HALF_UP")
            hit = [p for p in BS if q(p["cur"]) == abs(ve) and q(p["prev"]) == abs(vb) and (int(p["code"]) in mv or general)]
            if len(hit) > 1:
                lt = lead_text({c_: p_ for p_ in self.root.iter() for c_ in p_}, t)[-120:]
                side = 1 if re.search(r"(유동화자산|대출채권|채권)[^.]*변동", lt) else 2 if re.search(r"(사채|차입금|부채)[^.]*변동", lt) else 0
                hit = [p for p in hit if (int(p["code"]) < 200) == (side == 1)] if side else hit
            if len(hit) != 1:
                continue
            c = int(hit[0]["code"])
            dr, cr = mv.get(c, (Decimal(0), Decimal(0)))
            inc, dec = (dr, cr) if c < 200 else (cr, dr)
            if q(inc) - q(dec) != abs(ve) - abs(vb):
                continue
            set_cell(ci, fmt_num(q(inc)) if q(inc) else "-")
            set_cell(cd_, fmt_num(q(dec)) if q(dec) else "-")
            done += 1
        if done:
            self.issues.append(f"[셋팅] 첫 보고서 변동내역 표 {done}개 증가·감소를 분개장(이번 기)으로 채움 - 확인")

    def sibling_fin_names(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_FINNAME", "1") == "0":
            return
        BS = [p for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0 and isinstance(p.get("code"), (int, float)) and p["cur"]]
        names = {re.sub(r"\s", "", str(p["label"])) for p in BS}
        n = 0
        for t in tables:
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if not trs:
                continue
            h = re.sub(r"\s", "", text(cells(trs[0])[0]))
            side = range(100, 200) if "금융자산범주" in h else range(200, 300) if "금융부채범주" in h else None
            if side is None:
                continue
            for tr in trs[2:]:
                for c in cells(tr)[:2]:
                    lab = re.sub(r"\s", "", text(c))
                    if not lab or lab in names or parse_num(text(c)) is not None or re.search(r"합계|소계|범주|측정", lab):
                        continue
                    hit = [p for p in BS if int(p["code"]) in side and re.sub(r"\s", "", str(p["label"])).endswith(lab)
                           and not re.search(r"할인|충당금|차금", str(p["label"]))]
                    if len(hit) == 1:
                        set_cell(c, str(hit[0]["label"]).strip())
                        n += 1
        if n:
            self.issues.append(f"[셋팅] 첫 보고서 금융상품 범주 표 계정명 {n}개를 A 계정 이름으로")

    def shareholder_capital(self, tables):
        ""
        if os.environ.get("SPC_SH_CAPITAL", "1") == "0":
            return
        cap = next((Decimal(str(p["cur"])) for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0
                    and (p.get("code") == 411 or re.sub(r"\s|^\d+\.", "", str(p["label"])) == "자본금") and p["cur"]), None)
        if not cap:
            return
        for ti, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 2:
                continue
            hd = [re.sub(r"\s", "", text(c)) for c in cells(trs[0])]
            if not (hd and hd[0] in ("주주", "주주명", "출자자") and "주식수" in hd and "자본금" in hd):
                continue
            iq, ic = hd.index("주식수"), hd.index("자본금")
            body = [tr for tr in trs[1:] if len(cells(tr)) == len(hd)]
            qs = [parse_num(text(cells(tr)[iq])) for tr in body if not re.search(r"합\s*계", text(cells(tr)[0]))]
            tq = sum(q for q in qs if q)
            if not tq:
                continue
            unit = table_unit(tables, ti)
            for tr in body:
                c = cells(tr)[ic]
                q = parse_num(text(cells(tr)[iq]))
                if text(c).strip() not in ("", "-") or not q:
                    continue
                share = cap if re.search(r"합\s*계", text(cells(tr)[0])) else cap * Decimal(q) / Decimal(tq)
                set_cell(c, fmt_num((share / unit).quantize(Decimal(1), rounding="ROUND_HALF_UP")))

    def first_period_text(self):
        ""
        if self.pool.info.get("당기 기수") != 1 or "전기말" in self.pool.info or os.environ.get("SPC_FIRST_TEXT", "1") == "0":
            return
        D = r"\d{4}\s*년\s*\d{1,2}\s*월\s*\d{1,2}\s*일"
        n = 0
        for e in self.root.iter():
            for attr in ("text", "tail"):
                v = getattr(e, attr)
                if not v:
                    continue
                v2 = re.sub(r"(&cr;\s*)*제\s*0\s*(\(\s*전\s*\)\s*)?기\s*(" + D + r"\s*부\s*터\s*)?" + D + r"\s*(까\s*지|현\s*재)", "", v)
                v2 = re.sub(r"(" + D + r")\s*과\s*\1", r"\1", v2)
                v2 = re.sub(r"양\s*보고기간", "보고기간", v2)
                if v2 != v:
                    setattr(e, attr, v2)
                    n += 1
        par = {c: p for p in self.root.iter() for c in p}
        for t in list(self.root.iter("TABLE")):
            tt = re.sub(r"\s+", " ", " ".join(t.itertext()))
            if re.search(r"제\s*0\s*기", tt) and len(tt) < 120 and re.search(r"부\s*터|까\s*지|현\s*재", tt) and t in par:
                par[t].remove(t)
                n += 1
        for t in list(self.root.iter("TABLE")):
            g_ = grid(t)
            hit = next(((a_, b_) for tr, row in g_[:3] for c, a_, b_ in row if re.fullmatch(r"\s*제\s*0\s*(\(\s*전\s*\)\s*)?기\s*", text(c))), None)
            if not hit:
                continue
            a0, b0 = hit
            if any(a_ < a0 <= b_ or a_ <= b0 < b_ for tr, row in g_ for c, a_, b_ in row if not (a0 <= a_ and b_ <= b0)):
                continue
            for tr, row in g_:
                for c, a_, b_ in row:
                    if a0 <= a_ and b_ <= b0:
                        tr.remove(c)
            cg = t.find("COLGROUP")
            if cg is not None:
                for c in list(cg)[a0:b0 + 1]:
                    cg.remove(c)
            n += 1
        if self.sibling:
            self.issues.append("[확인] 첫 보고서: 서식 SPC 주석의 연혁 문장(설정일·명칭 변경·투자 대상 등)은 서식 SPC의 사실 - 이 법인 사실로 고칠 것")
        if re.search(r"제\s*0\s*기", " ".join(self.root.itertext())):
            self.issues.append("[확인] 제1기인데 서식 표 머리에 '제 0 기'가 남음 - 그 열을 지울지 확인")
        if n:
            self.issues.append(f"[첫 보고서] 제1기: 문장의 전기 흔적(제 0 기 구절·같은 날짜 두 번·'양 보고기간') {n}곳 지움 - 확인")

    def interim_other_matters(self):
        ""
        if self.annual is None or os.environ.get("SPC_OTHER_MATTERS", "1") == "0":
            return
        whole = " ".join(self.root.itertext())
        if any(re.search(r"기\s*타\s*사\s*항", e.text or "") for e in self.root.iter("SPAN")) or "검토결과" not in whole:
            return
        ann = self._old_periods(" ".join(self.annual.itertext())) or {}
        ce, rp = ann.get("ce"), ann.get("report")
        if not ce or not rp:
            self.issues.append("[확인] 검토보고서 '기타사항' 문단 없음 - 직전 연차 감사보고서의 결산일·보고서일을 못 읽어 넣지 않음")
            return
        atext = re.sub(r"\s", "", " ".join(self.annual.itertext()))
        op = "한정의견" if "한정의견" in atext else "부적정의견" if "부적정의견" in atext else "의견거절" if "의견거절" in atext else "적정의견"
        span = next((e for e in self.root.iter("SPAN") if "검토결과" in (e.text or "")), None)
        if span is None:
            return
        par = next((p for p in self.root.iter() if span in list(p)), None)
        if par is None:
            return
        m = re.search(r"상기\s*재무제표가\s*(.+?)에\s*따라", whole)
        std = m.group(1).strip() if m else "일반기업회계기준"
        k = lambda d: f"{d.year}년 {d.month}월 {d.day}일"
        sp = copy.deepcopy(span)
        sp.text = "기타사항&cr;"
        sp.tail = (f"본인은 {k(ce)} 현재의 재무상태표, 동일로 종료하는 회계연도의 손익계산서, 자본변동표 및 현금흐름표(이 검토보고서에는 첨부되지 않음)를 "
                   f"{std}에 따라 감사하였으며, {k(rp)}의 감사보고서에서 {op}을 표명하였습니다. 비교표시목적으로 첨부한 {k(ce)} 현재의 재무상태표는 "
                   f"위의 감사받은 재무상태표와 중요성의 관점에서 차이가 없습니다.&cr;&cr;")
        last = list(par)[-1]
        if last.tail:
            last.tail = re.sub(r"(&cr;\s*)+$", "&cr;&cr;\n", last.tail.rstrip())
        par.append(sp)
        self.issues.append(f"[확인] 검토보고서 '기타사항' 문단을 넣음(직전 연차 {k(ce)}·감사보고서일 {k(rp)}·{op} - 직전 연차 보고서에서) - 감사인·의견 확인")

    def sibling_drop_prior_cols(self):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_DROP_PREV", "1") == "0" or self.pool.info.get("당기 기수") != 1:
            return
        n = 0
        for t in list(self.root.iter("TABLE")):
            g = grid(t)
            pc = period_columns(g) if g else None
            if not pc and g and os.environ.get("SPC_SIB_DROP_DUPCUR", "1") != "0":
                for tr_, row_ in g[:3]:
                    cc_ = [(a, b) for c, a, b in row_ if CUR.search(text(c)) and not PRE.search(text(c))]
                    nm_ = {re.sub(r"\s", "", text(c)) for c, a, b in row_ if CUR.search(text(c)) and not PRE.search(text(c))}
                    if len(cc_) == 2 and len(nm_) == 1 and cc_[0][1] < cc_[1][0]:
                        pc = (cc_[0], cc_[1])
                        break
            if not pc:
                continue
            (ca, cb), (pa, pb) = pc
            if any(a < pa <= b or a <= pb < b for tr, row in g for c, a, b in row if not (pa <= a and b <= pb)):
                continue
            for tr, row in g:
                for c, a, b in row:
                    if pa <= a and b <= pb:
                        tr.remove(c)
            cg = t.find("COLGROUP")
            if cg is not None:
                cols = list(cg)
                for c in cols[pa:pb + 1]:
                    cg.remove(c)
            n += 1
        if n:
            self.issues.append(f"[첫 보고서] 제1기라 서식 표의 전기 열 묶음을 뺌: 표 {n}개 - 표 모양 확인")

    def sibling_equity_wp(self, tables):
        ""
        if not self.sibling or "_WP" not in self.pool.wb.sheetnames or "자변" not in self.pool.wb.sheetnames \
                or os.environ.get("SPC_SIB_EQ_WP", "1") == "0":
            return
        info = self.pool.info
        ce, pe = info.get("당기말"), info.get("전기말")
        if not ce:
            return
        ws = self.pool.wb["자변"]
        DT = re.compile(r"(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일")
        rows = [list(r) for r in ws.iter_rows(max_row=min(ws.max_row, 120), values_only=True)]
        hdr_i = next((i for i, r in enumerate(rows) if any(isinstance(v, str) and re.sub(r"\s", "", v) == "총계" for v in r)), None)
        if hdr_i is None:
            return
        hn = [re.sub(r"\s", "", str(v or "")) for v in rows[hdr_i]]
        num = lambda v: v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
        blocks, cur = [], None
        for r in rows[hdr_i + 1:]:
            if not r:
                continue
            ds = next((DT.search(v) for v in r[:4] if isinstance(v, str) and DT.search(v)), None)
            if ds:
                d = dt.date(*map(int, ds.groups()))
                if cur is None:
                    cur = dict(start=d, head=r, items=[])
                else:
                    cur.update(end=d, tail=r)
                    blocks.append(cur)
                    cur = None
                continue
            if cur is not None:
                nm = next((v for v in r[:4] if isinstance(v, str) and v.strip()), None)
                if nm:
                    cur["items"].append((nm.strip(), r))
        want = [b for b in blocks if b["end"] == pe] + [b for b in blocks if b["end"] == ce] if pe and info.get("당기 기수", 1) > 1 else [b for b in blocks if b["end"] == ce]
        if not want or want[-1]["end"] != ce:
            return
        t = next((x for x in tables if self._is_equity(grid(x)) if grid(x)), None)
        if t is None:
            return
        trs = [tr for tr in t.iter("TR") if cells(tr)]
        bh = [re.sub(r"\s|&cr;", "", text(c)) for c in cells(trs[0])]
        def wcol(h):
            if "자본금" in h or "원본" in h:
                return next((i for i, x in enumerate(hn) if x in ("원본", "자본금")), None)
            return next((i for i, x in enumerate(hn) if x and (x == h or h in x or x in h)), None)
        cols = [wcol(h) for h in bh[1:]]
        if any(c is None for c in cols):
            return
        body = trs[1:]
        dated = [tr for tr in body if re.search(r"\d{4}\.\d{2}\.\d{2}", text(cells(tr)[0]))]
        items_t = [tr for tr in body if tr not in dated and re.match(r"^\s*\d+\.", text(cells(tr)[0]))]
        if not dated:
            return
        tpl_d, tpl_i = dated[0], (items_t[0] if items_t else dated[0])
        par = self._parent(t, body[0])
        for tr in body:
            self._parent(t, tr).remove(tr)
        ROM = "ⅠⅡⅢⅣⅤⅥ"
        k = 0
        fmt = lambda v: fmt_num(Decimal(str(round(v)))) if v else "-"
        def put(tr, label, r):
            cs = cells(tr)
            set_cell(cs[0], label)
            for c, ci in zip(cs[1:], cols):
                set_cell(c, fmt(num(r[ci]) if ci < len(r) else 0))
            par.append(tr)
        for bi, b in enumerate(want):
            pre = bi == 0 and len(want) == 2
            put(copy.deepcopy(tpl_d), f"{ROM[k]}. {b['start']:%Y.%m.%d}({'전기초' if pre else '당기초'})", b["head"]); k += 1
            n = 0
            for nm, r in b["items"]:
                if any(num(r[ci]) for ci in cols if ci < len(r)):
                    n += 1
                    put(copy.deepcopy(tpl_i), f"{n}. {nm}", r)
            put(copy.deepcopy(tpl_d), f"{ROM[k]}. {b['end']:%Y.%m.%d}({'전기말' if pre else '당기말'})", b["tail"]); k += 1
        self.built = getattr(self, "built", set()) | {id(t)}
        self.issues.append("[첫 보고서] 자본변동표 본문을 조서 자변 묶음으로 다시 씀(줄 이름은 조서 그대로) - 확인")

    def sibling_scrub_names(self):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_SCRUB", "1") == "0":
            return
        ORG = re.compile(r"\(주\)|㈜|주식회사|유한회사|\(유\)|은행$|증권$|자산운용|저축은행|생명보험|캐피탈|투자조합|펀드서비스|투자신탁\s*\S*\d+\s*호")
        nz = lambda x: re.sub(r"\(주\)|㈜|주식회사|유한회사|\(유\)|\s|&cr;|\xa0", "", str(x or ""))
        ours = set()
        try:
            for ws in self.pool.wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    for v in row:
                        if isinstance(v, str) and 2 <= len(v) <= 200:
                            ours.add(nz(v))
        except Exception:
            return
        blob = "\n".join(ours)
        stmt = {id(t) for t in self.root.iter("TABLE") if self.kind.get(id(t))}
        n = 0
        for t in self.root.iter("TABLE"):
            if id(t) in stmt:
                continue
            for tr in t.iter("TR"):
                for c in cells(tr):
                    v = text(c).strip()
                    if not v or len(v) > 60 or parse_num(v) is not None or not ORG.search(v):
                        continue
                    if re.match(r"^\s*회사명\s*:", v):
                        continue
                    k = nz(v)
                    if len(k) < 2 or k in blob:
                        continue
                    set_cell(c, "")
                    n += 1
        if n:
            self.issues.append(f"[확인] 첫 보고서 서식: 표 안 거래처·종목·운용사 이름 {n}칸이 이 SPC 조서·A에 없어 비움(서식 SPC 이름) - 이 SPC 명세로 입력")

    def sibling_scrub_text(self):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_SCRUB_TEXT", "1") == "0":
            return
        nz = lambda x: re.sub(r"\(주\)|㈜|주식회사|유한회사|\(유\)|\s|&cr;|\xa0", "", str(x or ""))
        ours = set()
        try:
            for ws in self.pool.wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    for v in row:
                        if isinstance(v, str) and 2 <= len(v) <= 300:
                            ours.add(nz(v))
        except Exception:
            return
        src_ = getattr(self, "src_a", None)
        if src_ and os.path.exists(src_) and os.environ.get("SPC_SCRUB_SRC_A", "1") != "0":
            try:
                import convert_A as _ca
                for ws in openpyxl.load_workbook(_ca.as_xlsx(src_), read_only=True, data_only=True).worksheets:
                    for row in ws.iter_rows(values_only=True):
                        for v in row:
                            if isinstance(v, str) and 2 <= len(v) <= 300:
                                ours.add(nz(v))
            except Exception:
                pass
        try:
            k_ = 0
            for r_, ds_, fs_ in os.walk(getattr(self, "spc_dir", None) or "/nonexistent"):
                for f_ in fs_ + ds_:
                    ours.add(nz(f_))
                k_ += len(fs_) + len(ds_)
                if k_ > 5000:
                    break
        except Exception:
            pass
        ours.add(nz(self.pool.info.get("회사명") or ""))
        blob = "\n".join(ours)
        NAME = re.compile(r"[가-힣A-Za-z0-9·]{2,40}?(?:자산운용\s*주식회사|자산운용\s*\(주\)|자산운용㈜|자산운용|투자신탁\s*제?\s*\d+\s*호|유동화전문\s*유한회사|유동화전문\s*\(유\)|\(유\)|(?:위탁관리|자기관리|기업구조조정)?\s*부동산투자회사|리츠|프로젝트금융투자\s*주식회사|피에프브이|PFV|자산관리\s*(?:주식회사|㈜|\(주\))|AMC)(?!\s*(?:법|에\s*관한\s*법률|등에\s*관한))")
        tabs = {id(e) for t in self.root.iter("TABLE") for e in t.iter()}
        if os.environ.get("SPC_SCRUB_TABLE", "1") != "0":
            tabs = set()
        hit, n = [], 0
        for e in self.root.iter():
            if id(e) in tabs:
                continue
            for attr in ("text", "tail"):
                v = getattr(e, attr)
                if not v or not NAME.search(v):
                    continue
                def rep(m):
                    nm = m.group(0)
                    k = nz(nm)
                    if len(k) < 4 or k in blob or any(k in x or x in k for x in (nz(self.pool.info.get("회사명") or ""),) if x):
                        return nm
                    hit.append(nm.strip())
                    return "○○"
                nv = NAME.sub(rep, v)
                if nv != v:
                    setattr(e, attr, nv)
                    n += 1
        if os.environ.get("SPC_SIB_DATE_FLAG", "1") != "0":
            import datetime as _dt
            mine = set()
            try:
                for ws in self.pool.wb.worksheets:
                    for row in ws.iter_rows(values_only=True):
                        for v in row:
                            if isinstance(v, (_dt.datetime, _dt.date)):
                                mine.add(f"{v.year:04d}{v.month:02d}{v.day:02d}")
                            elif isinstance(v, str):
                                for m in re.finditer(r"(\d{4})\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})", v):
                                    mine.add(f"{int(m.group(1)):04d}{int(m.group(2)):02d}{int(m.group(3)):02d}")
            except Exception:
                mine = None
            if mine is not None:
                odd = []
                for e in self.root.iter():
                    if id(e) in tabs or e.tag not in ("P", "SPAN", "TITLE"):
                        continue
                    t_ = "".join(e.itertext()) if e.tag == "P" else (e.text or "")
                    for m in re.finditer(r"(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일", t_):
                        k_ = f"{int(m.group(1)):04d}{int(m.group(2)):02d}{int(m.group(3)):02d}"
                        if k_ not in mine and m.group(0) not in odd:
                            odd.append(m.group(0))
                if getattr(self, "tpl_after", False) and os.environ.get("SPC_TPL_AFTER_DROP", "1") != "0":
                    import datetime as _dt2
                    ce2 = self.pool.info.get("당기말")
                    ce2 = f"{ce2:%Y%m%d}" if isinstance(ce2, (_dt2.date, _dt2.datetime)) else None
                    gone2 = 0
                    if ce2:
                        for e in list(self.root.iter("P")):
                            if id(e) in tabs:
                                continue
                            t_ = "".join(e.itertext())
                            ks = [f"{int(m.group(1)):04d}{int(m.group(2)):02d}{int(m.group(3)):02d}" for m in re.finditer(r"(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일", t_)]
                            if any(k > ce2 and k not in mine for k in ks):
                                p_ = next((q for q in self.root.iter() if e in list(q)), None)
                                if p_ is not None:
                                    p_.remove(e)
                                    gone2 += 1
                    if gone2:
                        self.issues.insert(0, f"[확인] 서식이 결산일 뒤 보고서: 결산일 뒤 날짜가 든 문단 {gone2}개를 지움(후속사건 등) - 이 SPC 후속사건 있으면 입력")
                if odd:
                    self.issues.insert(0, f"[확인] 첫 보고서 서식: 문단 속 날짜 {len(odd)}개가 이 SPC 조서·A에 없음(서식 SPC의 설정일·설립일 등일 수 있음 - 문장째 확인): {', '.join(odd[:5])}")
        if n:
            self.issues.insert(0, f"[확인] 첫 보고서 서식: 문단 속 회사·펀드·운용사 이름 {len(hit)}곳이 이 SPC 조서·A에 없어 '○○'으로 막음(서식 SPC 이름 X5) - "
                               f"{', '.join(sorted(set(h[:20] for h in hit))[:4])} 자리에 이 SPC 이름 입력")

    def sibling_overview(self):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_OVERVIEW", "1") == "0":
            return
        nz = lambda v: re.sub(r"\s|&cr;|:|：", "", str(v or ""))
        KEYS = {"대표자": r"^(대표자|대표이사|대표자성명|대표)$", "본점": r"^(본점소재지|본점주소|소재지|주소|본점)$"}
        got = {}
        wbs = []
        src_ = getattr(self, "src_a", None)
        if src_ and os.path.exists(src_):
            try:
                import convert_A as _ca
                wbs.append(openpyxl.load_workbook(_ca.as_xlsx(src_), read_only=True, data_only=True))
            except Exception:
                pass
        wbs.append(self.pool.wb)
        for wb in wbs:
            for ws in wb.worksheets:
                if not re.search(r"기업개황|일반사항|회사개요|개요", ws.title):
                    continue
                for r in ws.iter_rows(max_row=80, max_col=12, values_only=True):
                    vs = list(r)
                    for j, v in enumerate(vs):
                        for k, pat in KEYS.items():
                            if k in got or not re.match(pat, nz(v)):
                                continue
                            val = next((x for x in vs[j + 1:] if isinstance(x, str) and x.strip() and not re.match(pat, nz(x))), None)
                            if val and len(val.strip()) >= 2:
                                got[k] = val.strip()
            if len(got) == 2:
                break
        nm_ = str(self.pool.info.get("회사명") or "").strip()
        if nm_ and os.environ.get("SPC_SIB_OVERVIEW_NAME", "1") != "0":
            got["회사명"] = nm_
            KEYS["회사명"] = r"^(회사명|법인명|상호)$"
        if not got:
            return
        n = 0
        for tb in self.root.iter("TABLE"):

            trs = list(tb.iter("TR"))
            if os.environ.get("SPC_SIB_OVERVIEW_TBL", "1") != "0":
                hit = {k for tr in trs for c in cells(tr) for k, pat in KEYS.items() if re.match(pat, nz(text(c)))}
                if len(hit) < 2:
                    continue
            for tr in trs:
                cs = cells(tr)
                for j, c in enumerate(cs[:-1]):
                    for k, pat in KEYS.items():
                        if k in got and re.match(pat, nz(text(c))) and nz(text(cs[j + 1])) != nz(got[k]):
                            set_cell(cs[j + 1], got[k])
                            n += 1
        if n:
            self.issues.append(f"[정리] 첫 보고서 회사 개요 표: 대표자·본점 소재지 {n}칸을 작성자 원본 A '기업개황' 칸으로 바꿈(서식 SPC 것 남음 막기)")

    def sibling_overview_mask(self):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_OV_MASK", "1") == "0":
            return
        nm_ = str(self.pool.info.get("회사명") or "")
        if re.search(r"투자\s*신탁|펀드", nm_) or re.search(r"투자\s*신탁", " ".join(self.root.itertext())[:3000]):
            return
        nz = lambda v: re.sub(r"[\s\xa0]|&cr;|:|：", "", str(v or ""))
        LAB = re.compile(r"^(대표자|대표이사|대표자성명|본점소재지|본점주소|소재지|주소|\(?전화\)?|전화번호|목적사업|사업목적|출자자|주주|출자자현황)$")
        try:
            _, troot = load_dsd(self.prior_path)
        except Exception:
            return
        def rows_of(root):
            out = {}
            for tb in root.iter("TABLE"):
                for tr in tb.iter("TR"):
                    cs = cells(tr)
                    if len(cs) < 2:
                        continue
                    k = nz(text(cs[0]))
                    if LAB.match(k):
                        out.setdefault(k, set()).add(nz(text(cs[-1])))
            return out
        tpl = rows_of(troot)
        sh = None
        if "주석" in self.pool.wb.sheetnames:
            ws = self.pool.wb["주석"]
            for r0, row in enumerate(ws.iter_rows(max_row=min(ws.max_row or 600, 600), max_col=14, values_only=True)):
                h = [nz(v) for v in row]
                j = next((k for k, v in enumerate(h) if v.startswith("주주")), None)
                if j is not None and len(h) > j + 3 and h[j + 3].startswith("지분율"):
                    sh = (r0, j)
                    break
            if sh:
                R = list(ws.iter_rows(min_row=sh[0] + 2, max_row=sh[0] + 12, max_col=14, values_only=True))
                ppl = []
                for r in R:
                    if not isinstance(r[sh[1]], str) or not nz(r[sh[1]]) or nz(r[sh[1]]) in ("합계", "계"):
                        break
                    ppl.append((str(r[sh[1]]).strip(), r[sh[1] + 3]))
                sh = "、".join(f"{a} (지분율 {Decimal(str(w)) * (100 if w <= 1 else 1):.0f}%)" if isinstance(w, (int, float)) else a for a, w in ppl) if ppl else None
        n, n_sh = 0, 0
        for tb in self.root.iter("TABLE"):
            for tr in tb.iter("TR"):
                cs = cells(tr)
                if len(cs) < 2:
                    continue
                k = nz(text(cs[0]))
                if not LAB.match(k) or k not in tpl:
                    continue
                v = nz(text(cs[-1]))
                if not v or v in ("-", "○○") or v not in tpl[k]:
                    continue
                if k.startswith("출자자") or k == "주주":
                    if sh and set_cell(cs[-1], sh):
                        n_sh += 1
                        continue
                if set_cell(cs[-1], "○○"):
                    n += 1
        if n or n_sh:
            self.issues.append(f"[확인] 첫 보고서 회사 개요·표지: 서식 SPC 값이 그대로 남은 대표자·소재지·전화·목적사업 {n}칸 '○○'으로 막음, 출자자 {n_sh}칸 = 조서 주주 블록 - 정관·등기부로 채울 것")

    def sibling_text(self):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_TEXT", "1") == "0":
            return
        info = self.pool.info
        cs_, ps_, ce_ = info.get("당기초"), info.get("전기초"), info.get("당기말")
        DT = re.compile(r"(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일")
        par = {c: p for p in self.root.iter() for c in p}
        n = [0, 0, 0]
        try:
            p0 = int(info.get("전기 기수")) <= 0
        except (TypeError, ValueError):
            p0 = False
        if p0 and os.environ.get("SPC_SIB_P0_ROW", "1") != "0":
            for tr in list(self.root.iter("TR")):
                t_ = re.sub(r"\s+", " ", " ".join(tr.itertext())).strip()
                if len(t_) < 90 and len(cells(tr)) == 1 and re.search(r"제\s*0\s*\(\s*전\s*\)\s*기", t_) and tr in par:
                    par[tr].remove(tr)
                    n[0] += 1
        if cs_ and ps_ and ce_ and (ce_ - cs_).days < 300 and ps_ > dt.date(cs_.year - 1, cs_.month, cs_.day):
            for tr in list(self.root.iter("TR")):
                t_ = " ".join(tr.itertext())
                ds = [dt.date(int(a), int(b), int(c)) for a, b, c in DT.findall(t_)]
                if len(ds) >= 2 and all(d < cs_ for d in ds) and re.search(r"부\s*터", t_) and tr in par:
                    par[tr].remove(tr)
                    n[0] += 1
            for t in list(self.root.iter("TABLE")):
                t_ = re.sub(r"\s+", " ", " ".join(t.itertext()))
                ds = [dt.date(int(a), int(b), int(c)) for a, b, c in DT.findall(t_)]
                if len(ds) >= 2 and all(d < cs_ for d in ds) and re.search(r"부\s*터", t_) and len(t_) < 90 and t in par:
                    par[t].remove(t)
                    n[0] += 1
        ours = re.sub(r"\(유\)|유한회사|\s", "", str(info.get("회사명") or ""))
        if ours and os.environ.get("SPC_SIB_COVER", "1") != "0":
            full_ = str(info.get("회사명") or "").strip()
            seq = [(e, a_) for e in self.root.iter() for a_ in ("text", "tail") if (getattr(e, a_) or "").strip()]
            for k_, (e, a_) in enumerate(seq[:-1]):
                v_ = getattr(e, a_).strip()
                nxt = getattr(seq[k_ + 1][0], seq[k_ + 1][1]).strip()
                if re.search(r"재무제표에\s*대한\s*(검토|감사)\s*보고서", nxt) and len(v_) < 60 and "보고서" not in v_ and \
                        re.search(r"제\s*\d+\s*차|유한회사|\(유\)|주식회사|투자신탁|투자회사|유동화", v_) and re.sub(r"\(유\)|유한회사|\s", "", v_) != ours:
                    setattr(e, a_, getattr(e, a_).replace(v_, full_))
                    n[1] += 1
            for e in self.root.iter():
                for a_ in ("text", "tail"):
                    v_ = getattr(e, a_) or ""
                    m_ = re.search(r"((?:우리는|본인은)\s*(?:별첨된\s*)?)(.{4,80}?)(\s*\(이하[^)]*\))?(의\s*(?:반기|분기)?\s*재무제표)", v_)
                    if m_ and re.sub(r"\(유\)|유한회사|\s", "", m_.group(2)) != ours and not re.search(r"[.,]", m_.group(2)):
                        setattr(e, a_, v_[:m_.start(2)] + full_ + v_[m_.end(2):])
                        n[1] += 1
        if not ours:
            self.issues.append("[확인] 첫 보고서 서식: A 일반사항에 이 법인 회사명이 없어 서식 SPC 이름을 바꾸지 못함 - 의견 문단·표지·문서 머리 회사명 확인")
        if ours:
            alltext = " ".join(self.root.itertext())
            others = {re.sub(r"\s", "", m) for m in re.findall(r"회사명\s*:\s*([^&\n]+?)\s*유한회사", alltext)} - {ours}
            others0 = set(others)
            if os.environ.get("SPC_SIB_META", "1") != "0":
                for cn_ in self.root.iter("COMPANY-NAME"):
                    if (cn_.text or "").strip() != str(info.get("회사명") or "").strip():
                        tn_ = re.sub(r"\(유\)|유한회사|\(주\)|㈜|주식회사|\s|&cr;", "", cn_.text or "")
                        if os.environ.get("SPC_SIB_TPL_NAME", "1") != "0" and len(tn_) >= 4 and tn_ != ours:
                            others.add(tn_)
                        cn_.text = str(info.get("회사명") or "")
                        n[1] += 1
                    for k_ in [k for k in cn_.attrib if k.upper() == "AREGCIK"]:
                        cn_.set(k_, "")
                for ex_ in self.root.iter("EXTRACTION"):
                    if ex_.get("ACODE") == "CRP_RGS_NO" and (ex_.text or "").strip():
                        ex_.text = ""
                        n[1] += 1
            if os.environ.get("SPC_SIB_NAME_ANY", "1") != "0":
                for c_ in self.root.iter():
                    m_ = re.match(r"^\s*회사명\s*:\s*(.+?)\s*$", c_.text or "")
                    if m_:
                        nm_ = re.sub(r"\(유\)|유한회사|\s", "", m_.group(1))
                        if nm_ and nm_ != ours and len(nm_) >= 4:
                            others.add(nm_)
                for m_ in re.finditer(r"(?:우리는|본인은)\s*(?:별첨된\s*)?(.{4,60}?)의\s*(?:반기|분기)?\s*재무제표", alltext):
                    g_ = m_.group(1)
                    if os.environ.get("SPC_OPN_NAME_IHA", "1") != "0":
                        g_ = re.split(r"\s*[(（]\s*이\s*하", g_)[0]
                    nm_ = re.sub(r"\(유\)|유한회사|\s", "", g_)
                    if nm_ and nm_ != ours and len(nm_) >= 4 and not re.search(r"[.,·]", nm_):
                        others.add(nm_)
            others = {o for o in others if o}
            par = {c: p for p in self.root.iter() for c in p}
            for tr in list(self.root.iter("TR")):
                t_ = re.sub(r"\s", "", " ".join(tr.itertext()))
                if re.match(r"^회사명:", t_) and any(o and o in t_ for o in others0) and tr in par:
                    par[tr].remove(tr)
                    n[1] += 1
            sep_ = r"(?:\s|&cr;)*" if os.environ.get("SPC_SIB_NAME_CR", "1") != "0" else r"\s*"
            pats_ = [re.compile(sep_.join(map(re.escape, o))) for o in sorted(others, key=len, reverse=True)]
            for e in self.root.iter():
                for attr in ("text", "tail"):
                    v = getattr(e, attr)
                    if v and any(pt.search(v) for pt in pats_):
                        for pt in pats_:
                            v = pt.sub(ours, v)
                        setattr(e, attr, v)
                        n[1] += 1
        est = None
        try:
            ws_ = self.pool.wb["일반사항"]
            kisu = next((r[1] for r in ws_.iter_rows(values_only=True) if r and r[0] == "당기 기수"), None)
            est = ps_ if kisu == 2 else cs_ if kisu == 1 else None
        except Exception:
            pass
        if est and os.environ.get("SPC_SIB_EST", "1") != "0":
            fe = f"{est:%Y}년 {est:%m}월 {est:%d}일"
            for e in self.root.iter():
                for attr in ("text", "tail"):
                    v = getattr(e, attr)
                    if v and re.search(r"설립", v):
                        v2 = re.sub(r"\d{4}년\s*\d{1,2}월\s*\d{1,2}일(?=에\s*설립)", fe, v)
                        if v2 != v:
                            setattr(e, attr, v2)
                            n[2] += 1
            for tr in self.root.iter("TR"):
                cs__ = cells(tr)
                for k, c in enumerate(cs__[:-1]):
                    if re.sub(r"\s", "", text(c)) in ("설립연월일", "설립일") and DT.search(text(cs__[k + 1])):
                        set_cell(cs__[k + 1], fe)
                        n[2] += 1
        self.issues.append("[확인] 첫 보고서: 대표자·본점 소재지·사업지·약정 문구는 서식 SPC 것이 남아 있을 수 있음 - 정관·약정서로 바꿀 것")
        bp = getattr(self, "b_path", None)
        if bp and os.path.exists(bp):
            try:
                wb = openpyxl.load_workbook(bp, read_only=True, data_only=True)
                R = list(wb["자금판_명세"].iter_rows(values_only=True))
                wb.close()
                h = next(k for k, r in enumerate(R) if r and "금액구분" in [str(x or "").strip() for x in r])
                H = [str(x or "").strip() for x in R[h]]
                ix = {k: H.index(k) for k in ("유출입", "금액구분", "거래일", "표준계정")}
                iss = [r[ix["거래일"]] for r in R[h + 1:] if len(r) > max(ix.values()) and r[ix["금액구분"]] == "원금" and r[ix["유출입"]] == "유입"
                       and isinstance(r[ix["표준계정"]], (int, float)) and int(r[ix["표준계정"]]) in (220, 221, 226, 236) and isinstance(r[ix["거래일"]], dt.datetime)]
                mat = [r[ix["거래일"]] for r in R[h + 1:] if len(r) > max(ix.values()) and r[ix["금액구분"]] == "원금" and r[ix["유출입"]] == "유출"
                       and isinstance(r[ix["표준계정"]], (int, float)) and int(r[ix["표준계정"]]) in (220, 221, 226, 236) and isinstance(r[ix["거래일"]], dt.datetime)]
            except Exception:
                iss, mat = [], []
            f = lambda d: f"{d:%Y}년 {d:%m}월 {d:%d}일"
            for e in self.root.iter():
                for attr in ("text", "tail"):
                    v = getattr(e, attr)
                    if not v:
                        continue
                    v2 = v
                    if mat and len({d.date() for d in mat}) == 1:
                        v2 = re.sub(r"(원금은\s*)\d{4}년\s*\d{1,2}월\s*\d{1,2}일", lambda m: m.group(1) + f(mat[0]), v2)
                    if v2 != v:
                        setattr(e, attr, v2)
                        n[2] += 1

            if iss and mat:
                for e in self.root.iter():
                    for attr in ("text", "tail"):
                        v = getattr(e, attr)
                        if v and re.search(r"자산유동화\s*기간", v):
                            v2 = re.sub(r"(자산유동화\s*기간[\s\S]{0,40}?)\d{4}년\s*\d{1,2}월\s*\d{1,2}일(\s*부\s*터\s*)\d{4}년\s*\d{1,2}월\s*\d{1,2}일",
                                        lambda m: m.group(1) + f(min(iss)) + m.group(2) + f(max(mat)), v)
                            if v2 != v:
                                setattr(e, attr, v2)
                                n[2] += 1
        if any(n):
            self.issues.append(f"[셋팅] 첫 보고서 글자: 전기 기간 줄 {n[0]}개 지움, 서식 회사 이름 {n[1]}곳 바꿈, 유동화 기간·상환일 {n[2]}곳 = B 자금판 - 확인")

    def sibling_indirect(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_INDIRECT", "1") == "0":
            return
        if os.environ.get("SPC_SIB_BS_STDCODE", "1") != "0" and self._bs_nonstd():
            return
        t = next((x for x in tables if any(re.search(r"현금\s*(의\s*)?유출이\s*없는", row_label(r, 1)) for tr, r in (grid(x) or []))), None)
        if t is None:
            return
        g = grid(t)
        pcs = period_columns(g)
        if not pcs:
            return
        ca, cb = pcs[0]
        unit = table_unit(tables, tables.index(t))
        cell_of = lambda row: next((c for c, a, b in row[1:] if ca <= a <= cb), None)
        info = self.pool.info
        d0, d1 = info.get("당기초"), info.get("당기말")
        amort = new_disc = Decimal(0)
        if "분개" in self.pool.wb.sheetnames and d0 and d1:
            for r in self.pool.wb["분개"].iter_rows(min_row=7, values_only=True):
                if len(r) < 9 or not isinstance(r[1], dt.datetime) or not (d0 <= r[1].date() <= d1):
                    continue
                if r[2] in (222, 230) and isinstance(r[4], (int, float)):
                    new_disc += Decimal(str(r[4]))
                if r[6] in (222, 230) and isinstance(r[8], (int, float)):
                    amort += Decimal(str(r[8]))
        q = lambda v: (Decimal(v) / unit).quantize(Decimal(1), rounding="ROUND_HALF_UP")
        lab = lambda tr: text(cells(tr)[0]).strip() if cells(tr) else ""
        def secs():
            out, cur = {}, None
            for tr in [tr for tr in t.iter("TR") if cells(tr)]:
                m = re.match(r"^(\d+)\.", lab(tr))
                if m:
                    cur = int(m.group(1))
                    out[cur] = [tr, []]
                elif cur and re.match(r"^[가-하]\.", lab(tr)):
                    out[cur][1].append(tr)
            return out
        val_cell = lambda tr: next((c for c in cells(tr)[1:] if text(c).strip() or True), None)
        def cur_cell(tr):
            row = next((r for x, r in grid(t) if x is tr), None)
            return cell_of(row) if row else None
        def insert_after(ref, label, v):
            nt = copy.deepcopy(ref)
            set_cell(cells(nt)[0], label)
            par = self._parent(t, ref)
            par.insert(list(par).index(ref) + 1, nt)
            c = cur_cell(nt)
            if c is not None:
                set_cell(c, fmt_num(q(v)) if q(v) else "-")
                self.won[id(c)] = Decimal(v)
            return nt
        added = []
        S = secs()
        if amort > 0 and 2 in S and S[2][1] and not re.search(r"할인발행차금\s*상각", text(t)):
            insert_after(S[2][1][-1], "가. 사채할인발행차금상각", amort)
            added.append("사채할인발행차금상각")
            S = secs()
            if 4 in S:
                for tr in S[4][1]:
                    if re.search(r"사채의?\s*증가", lab(tr)) and not re.search(r"할인", lab(tr)):
                        book = self._indirect_line(lab(tr), 1)
                        c = cur_cell(tr)
                        if book is not None and c is not None:
                            set_cell(c, fmt_num(q(book - amort)))
                            self.won[id(c)] = Decimal(book) - amort
        if 4 in S and S[4][1]:
            have = {re.sub(r"^[가-하]\.\s*|의?\s*(감소|증가)\s*\(.*$|\s", "", lab(tr)) for tr in S[4][1]}
            BS = {}
            for p in self.pool.pairs:
                if p["sheet"] != "BS" or p.get("col", 0) != 0 or not p.get("code"):
                    continue
                c = int(p["code"])
                if c not in (112, 113, 115, 116, 117, 134, 211, 212, 213, 214, 215, 217, 239):
                    continue
                nm = "선급법인세" if c == 134 else re.sub(r"\s", "", str(p["label"]))
                d = Decimal(str(p["cur"] or 0)) - Decimal(str(p["prev"] or 0))
                BS.setdefault(nm, [c < 200, Decimal(0)])[1] += d
            if os.environ.get("SPC_SIB_IND_FILL", "1") != "0":
                for tr in secs()[4][1]:
                    k_ = re.sub(r"^[가-하]\.\s*|의?\s*(감소|증가)\s*\(.*$|\s", "", lab(tr))
                    c = cur_cell(tr)
                    if k_ in BS and c is not None and not text(c).strip() and BS[k_][1] and q(BS[k_][1]):
                        asset, d = BS[k_]
                        v = -d if asset else d
                        set_cell(c, fmt_num(q(v)))
                        self.won[id(c)] = Decimal(v)
                        added.append(k_ + "(빈칸)")
            for nm, (asset, d) in BS.items():
                if not d or nm in have or q(d) == 0:
                    continue
                rows4 = secs()[4][1]
                kind = [tr for tr in rows4 if re.search(r"감소\s*\(\s*증가" if asset else r"증가\s*\(\s*감소", lab(tr))]
                ref = (kind or rows4)[-1]
                insert_after(ref, f"가. {nm}의 " + ("감소(증가)" if asset else "증가(감소)"), -d if asset else d)
                added.append(nm)
        if not added:
            return
        S = secs()
        for k, (h, kids) in S.items():
            for n, tr in enumerate(kids):
                set_cell(cells(tr)[0], re.sub(r"^[가-하]\.", f"{self.KOR[n % 14]}.", lab(tr), count=1))
            if k == 3 and not kids and cur_cell(h) is not None and not text(cur_cell(h)).strip():
                set_cell(cur_cell(h), "-")
            if k in (2, 3, 4) and kids:
                vs = [parse_num(text(cur_cell(tr))) if cur_cell(tr) is not None else None for tr in kids]
                hc = cur_cell(h)
                if hc is not None and all(v is not None or text(cur_cell(tr)).strip() in ("", "-") for v, tr in zip(vs, kids)):
                    tot = sum((v or 0) for v in vs)
                    set_cell(hc, fmt_num(tot) if tot else "-")
        vals = {}
        for k in (1, 2, 3, 4):
            c = cur_cell(S[k][0]) if k in S else None
            v = parse_num(text(c)) if c is not None else None
            vals[k] = v or 0
        tot = next((h for k, (h, kids) in S.items() if k >= 5 and re.search(r"영업활동.*(창출|현금)", lab(h))), None)
        if tot is not None and cur_cell(tot) is not None:
            set_cell(cur_cell(tot), fmt_num(vals[1] + vals[2] - abs(vals[3]) + vals[4]))
        self.issues.append(f"[셋팅] 첫 보고서 간접법 주석에 A로 줄을 더함: {', '.join(added)} - 확인")

    def sibling_wp(self, tables):
        ""
        RO = r"^\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+|[IVX]+)\s*\."
        sq = lambda x: re.sub(r"\s|\xa0", "", str(x or ""))
        done = 0
        for sh in ("BS", "IS", "CF"):
            t = next((x for x in tables if self.kind.get(id(x)) == sh), None)
            P = sorted((p for p in self.pool.pairs if p["sheet"] == sh), key=lambda p: p["row"])
            if t is None or not P:
                continue
            g = grid(t)
            pc = period_columns(g)
            if not pc or pc[0][1] - pc[0][0] != 1 or pc[1][1] - pc[1][0] != 1:
                continue
            (ca, cb), (pa, pb) = pc
            trs = [tr for tr, row in g]
            lab = lambda tr: text(cells(tr)[0]) if cells(tr) else ""
            hdr_n = next((k for k, tr in enumerate(trs) if parse_num(text(cells(tr)[0])) is None and re.search(r"과\s*목", lab(tr))), 0)
            body = trs[hdr_n + 1:]
            if sh == "BS":
                if os.environ.get("SPC_SIB_WP_BS", "1") == "0":
                    continue
                is_struct = lambda l: sq(l) in ("자산", "부채", "자본")
                is_keep = lambda l: is_struct(l) or "총계" in sq(l) or (sq(l).startswith("(") and re.search(r"발행좌수|기준가격", l))
            elif sh == "IS":
                is_keep = lambda l: bool(re.search(r"당기순|천좌당|1,000좌당|좌당", l))
            else:
                is_keep = lambda l: bool(re.search(r"외화|현금의\s*증|기초의\s*현금|기말의\s*현금|기\s*초\s*의\s*현\s*금|기\s*말\s*의\s*현\s*금", l))
            data = [tr for tr in body if not is_keep(lab(tr)) and lab(tr).strip()]
            if sh != "BS":
                k_end = next((k for k, tr in enumerate(body) if is_keep(lab(tr))), None)
                if k_end is None:
                    continue
                data = [tr for tr in body[:k_end] if lab(tr).strip()]
            sum_tpl = next((tr for tr in data if re.match(RO, lab(tr))), None)
            det_tpl = next((tr for tr in data if re.match(r"^\s*(\(\d+\)|\d+\.|[가-하]\.)", lab(tr))), None)
            if sum_tpl is None or det_tpl is None:
                continue

            endk = (lambda l: "총계" in sq(l)) if sh == "BS" else ((lambda l: re.search(r"당기순", l)) if sh == "IS" else (lambda l: re.search(r"현금의\s*증", l)))
            rows_, seen_ = [], set()
            sec = ""
            for p in P:
                l = re.sub(r"\s+", " ", str(p["label"] or "")).strip()
                if os.environ.get("SPC_SIB_LABEL_DEDUP", "1") != "0":
                    l = re.sub(r"^((?:\(\d+\)|\d+\.|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.|[IVX]+\.)\s*)?(.+?)\s+\2$", lambda m_: (m_.group(1) or "") + m_.group(2), l)
                    m2_ = re.match(r"^(?:\d+\.\s*)?(\S+)\s+([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.)\s*(\S+)$", l)
                    if m2_ and m2_.group(1) in m2_.group(3):
                        l = f"{m2_.group(2)} {m2_.group(1)}"
                if not l:
                    continue
                if sh != "BS" and endk(l):
                    break
                if sh == "BS" and "총계" in sq(l):
                    rows_.append(("T", l, p))
                    continue
                if not (p["cur"] or p["prev"]):
                    continue
                if re.match(RO, l) or re.match(r"^\(\d+\)", l) or (sh == "CF" and re.match(r"^\d+\.", l)):
                    sec = sq(l)
                key = (sec, sq(re.sub(r"^\s*(\(\d+\)|\d+\.|[가-하]\.|[가-하](?=\s))\s*", "", l)))
                if key in seen_:
                    continue
                seen_.add(key)
                rows_.append(("R", l, p))
            if len([r for r in rows_ if r[0] == "R"]) < 3:
                continue
            par = self._parent(t, data[0])
            for tr in data:
                self._parent(t, tr).remove(tr)
            q = lambda v: fmt_num(Decimal(str(round(v)))) if v else "-"
            def make(l, p, sect):
                is_sum = bool(re.match(RO, l))
                nt = copy.deepcopy(sum_tpl if is_sum else det_tpl)
                cs = grid_row(nt)
                if not set_cell(cs[0][0], l) and os.environ.get("SPC_SIB_LABEL_FORCE", "1") != "0":
                    c0_ = cs[0][0]
                    keep_ = next((x for x in c0_.iter() if x is not c0_ and x.tag == "SPAN"), None)
                    for x in list(c0_):
                        c0_.remove(x)
                    c0_.text = None
                    if keep_ is not None:
                        for y in list(keep_):
                            keep_.remove(y)
                        keep_.text, keep_.tail = l, None
                        c0_.append(keep_)
                    else:
                        c0_.text = l
                neg_ok = not ((sh == "IS" and re.search(r"비용|손실|차손", l + " " + sect)) or (sh == "CF" and "유출" in l + " " + sect))
                f = (lambda v: v) if neg_ok else (lambda v: abs(v))
                for c, a_, b_ in cs[1:]:
                    if a_ == (cb if is_sum else ca):
                        set_cell(c, q(f(p["cur"])))
                    elif a_ == (pb if is_sum else pa):
                        set_cell(c, q(f(p["prev"])))
                    elif ca <= a_ <= pb:
                        set_cell(c, "")
                return nt
            def number(rs):
                out, n_, sect = [], 0, ""
                KO = "가나다라마바사아자차카타파하"
                for kind, l, p in rs:
                    if kind == "T":
                        out.append((kind, l, p, sect))
                        continue
                    if re.match(RO, l) or (sh != "CF" and re.match(r"^\(\d+\)", l)) or (sh == "CF" and re.match(r"^\d+\.", l)):
                        n_ = 0
                        sect = l if re.match(RO, l) or sh == "CF" else sect + " " + l
                        if re.match(RO, l):
                            sect = l
                        out.append((kind, l, p, sect))
                        continue
                    base = re.sub(r"^\s*(\d+\.|[가-하]\.|[가-하](?=\s))\s*", "", l)
                    n_ += 1
                    l2 = (f"{KO[min(n_, len(KO)) - 1]}. {base}" if sh == "CF" else f"{n_}. {base}")
                    out.append((kind, l2, p, sect))
                return out
            nr = number(rows_)
            if sh == "BS":
                kids = [tr for tr in body if tr not in data]
                heads = {sq(lab(tr)): tr for tr in kids if is_struct(lab(tr))}
                tots = [tr for tr in kids if "총계" in sq(lab(tr))]
                blk, blocks_ = [], []
                for kind, l, p, sect in nr:
                    if kind == "T":
                        blocks_.append((blk, l, p))
                        blk = []
                    else:
                        blk.append((l, p, sect))
                order = ["자산", "부채", "자본"]
                bi = 0
                for items, tl, tp in blocks_:
                    tk = sq(tl)
                    ttr = next((tr for tr in tots if sq(lab(tr)).replace("와", "및") == tk.replace("와", "및") or sq(lab(tr)) == tk), None)
                    if ttr is None and re.search(r"부채.*자본", tk):
                        ttr = next((tr for tr in tots if re.search(r"부채.*자본", sq(lab(tr)))), None)
                    if ttr is not None:
                        for c, a_, b_ in grid_row(ttr)[1:]:
                            if a_ == cb:
                                set_cell(c, q(tp["cur"]))
                            elif a_ == pb:
                                set_cell(c, q(tp["prev"]))
                    if items and bi < len(order) and order[bi] in heads:
                        h = heads[order[bi]]
                        pp = self._parent(t, h)
                        pos = list(pp).index(h) + 1
                        for j, (l, p, sect) in enumerate(items):
                            pp.insert(pos + j, make(l, p, sect))
                    if items:
                        bi += 1
            else:
                end_tr = next(tr for tr in body if is_keep(lab(tr)))
                pp = self._parent(t, end_tr)
                pos = list(pp).index(end_tr)
                for j, (kind, l, p, sect) in enumerate(nr):
                    pp.insert(pos + j, make(l, p, sect))
                nis_ = lambda x: re.sub(r"(당기|반기|분기)순(이익\(?손실\)?|손익|이익)", r"\1순이익", x) if _NI_SYN else x
                endp = {nis_(sq(re.sub(RO, "", str(p["label"] or "")))): p for p in P if re.match(RO, str(p["label"] or "").strip())}
                for tr in body:
                    if not is_keep(lab(tr)):
                        continue
                    k = nis_(sq(re.sub(RO, "", lab(tr))))
                    k = re.sub(r"\(.*?\)", "", k)
                    unit_ = bool(re.search(r"좌당", k))
                    p = next((v for kk, v in endp.items() if kk and (bool(re.search(r"좌당", kk)) == unit_)
                              and (unit_ or re.sub(r"\(.*?\)", "", kk) in k or k in re.sub(r"\(.*?\)", "", kk))), None)
                    if p is None:
                        continue
                    f2 = lambda v: (f"({abs(v):,.2f})" if v < 0 else f"{v:,.2f}") if v else "-"
                    for c, a_, b_ in grid_row(tr)[1:]:
                        if a_ == cb:
                            set_cell(c, f2(p["cur"]) if unit_ else q(p["cur"]))
                        elif a_ == pb:
                            set_cell(c, f2(p["prev"]) if unit_ else q(p["prev"]))
            self.frozen.add(id(t))
            done += 1
            self.issues.append(f"[첫 보고서] {sh} 본문 줄을 조서 {sh} 시트 줄로 다시 씀({len(nr)}줄) - 줄 이름은 조서 그대로, 확인")
        return done

    def sibling_rows(self, tables):
        ""
        changed = 0
        for sh in ("IS", "CF"):
            t = next((x for x in tables if self.kind.get(id(x)) == sh), None)
            if t is None or id(t) in self.frozen:
                continue
            secs = self._a_sections(sh)
            if not any(v for k, v in secs):
                continue
            trs = list(t.iter("TR"))
            parent = {c: p for p in t.iter() for c in p}
            lab = lambda tr: re.sub(r"\s+", " ", text(cells(tr)[0])).strip() if cells(tr) else ""
            item_re = r"^\d+\." if sh == "IS" else r"^[가-하]\."
            head_re = r"^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\." if sh == "IS" else r"^\d+\."
            i = 0
            while i < len(trs):
                h = lab(trs[i])
                if not re.match(head_re, h):
                    i += 1
                    continue
                hk = re.sub(r"[\s\d.ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]|\(.*?\)", "", h)
                want = next((v for k, v in secs if k and (k in hk or hk in k)), None)
                j = i + 1
                items = []
                plain_ = lambda x: sh == "IS" and os.environ.get("SPC_SIB_IS_PLAIN", "1") != "0" and x and \
                    not re.match(r"^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]|^\d+\.|^[가-하]\.|^\(|^(기본|희석)?주당", x)
                while j < len(trs) and not re.match(head_re, lab(trs[j])) and (re.match(item_re, lab(trs[j])) or plain_(lab(trs[j]))):
                    items.append(trs[j])
                    j += 1
                if want is None or (not items and not want):
                    i = j
                    continue
                def nk(x):
                    k = re.sub(r"\s", "", re.sub(r"^(\d+|[가-하])\.\s*|\(주석[^)]*\)", "", x))
                    k = re.sub(r"유동화대출채권의?(취득|양수)", "유동화대출채권의양수", k)
                    k = re.sub(r"유동화(대출채권|자산)이자수익", "유동화자산이자수익", k)
                    return norm_label(re.sub(r"의(발행|이자비용)", r"\1", k))
                keep = {}
                for tr in items:
                    n = nk(lab(tr))
                    for w in want:
                        if w not in keep and (nk(w) == n or sim(nk(w), n) >= 0.9):
                            keep[w] = tr
                            break
                free = [tr for tr in items if tr not in keep.values()]
                new = []
                for w in want:
                    tr = keep.get(w)
                    if tr is None:
                        anyitem = next((x for x in trs if re.match(item_re, lab(x))), trs[i])
                        src = free.pop(0) if free else copy.deepcopy(items[-1] if items else anyitem)
                        cs = cells(src)
                        for c in cs[1:]:
                            if text(c).strip():
                                set_cell(c, "0")
                        set_cell(cs[0], w)
                        tr = src
                        changed += 1
                    new.append((w, tr))
                for tr in free:
                    parent[tr].remove(tr)
                    changed += 1
                par = parent[trs[i]]
                pos = list(par).index(trs[i])
                for k, (w, tr) in enumerate(new):
                    if tr in list(par):
                        par.remove(tr)
                    par.insert(pos + 1 + k, tr)
                    pre = f"{k + 1}. " if sh == "IS" else f"{self.KOR[k % 14]}. "
                    old_ = text(cells(tr)[0])
                    note = re.search(r"\(주석[^)]*\)", old_) if nk(old_) == nk(w) else None
                    set_cell(cells(tr)[0], pre + re.sub(r"^(\d+|[가-하])\.\s*|\s*\(주석[^)]*\)", "", w if nk(old_) != nk(w) else old_).strip() + (note.group(0) if note else ""))
                trs = list(t.iter("TR"))
                parent = {c: p for p in t.iter() for c in p}
                i = trs.index(new[-1][1]) + 1 if new else i + 1
        if changed:
            self.issues.append(f"[셋팅] 서식 손익계산서·현금흐름표 항목 줄을 A 금액 있는 항목으로 맞춤({changed}줄)")
        return changed

    def _book(self, name):
        ""
        P = sorted((p for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0), key=lambda p: p["row"])
        k = lambda x: re.sub(r"^\s*(\d+\.|[ⅠⅡⅢⅣⅤ]+\.)?\s*|\(주석[^)]*\)|\s", "", str(x))
        nm = k(name)
        if nm == "현금및현금성자산":
            cs = [p for p in P if (p.get("code") or 0) in range(101, 112)]
            if cs:
                c_, p_ = sum(p["cur"] or 0 for p in cs), sum(p["prev"] or 0 for p in cs)
                return c_, p_, c_, p_, Decimal(0), Decimal(0)
        for i, p in enumerate(P):
            if k(p["label"]) == nm or k(p["label"]).replace("유동화", "") == nm.replace("유동화", ""):
                gc, gp = p["cur"] or 0, p["prev"] or 0
                dc = dp = Decimal(0)
                for q in P[i + 1:]:
                    if re.search(r"^(대손충당금|사채할인발행차금|현재가치할인차금)$", k(q["label"])):
                        dc, dp = dc - abs(q["cur"] or 0), dp - abs(q["prev"] or 0)
                    elif q["cur"] or q["prev"]:
                        break
                return gc + dc, gp + dp, gc, gp, dc, dp
        return None

    def fill_shareholders(self, tables):
        ""
        spc_dir = getattr(self, "spc_dir", None)
        if not spc_dir or os.environ.get("SPC_SHAREHOLDERS", "1") == "0":
            return
        info = self.pool.info
        sts = [t for t in tables if re.search(r"주주명", text(t)) and re.search(r"주식수", text(t)) and re.search(r"지분율", text(t))]
        if not sts:
            return
        import 주주명부
        strip = lambda n: re.sub(r"\s|주식회사|\(주\)|㈜", "", str(n))
        for t, when in zip(sts, [info.get("당기말"), info.get("전기말")]):
            if not when:
                continue
            L, src = 주주명부.ledger(spc_dir, when)
            if not L:
                continue
            trs = list(t.iter("TR"))
            body = [tr for tr in trs[2:] if cells(tr) and text(cells(tr)[0]).strip()]
            tot = next((tr for tr in body if re.search(r"합\s*계", text(cells(tr)[0]))), None)
            rows = [tr for tr in body if tr is not tot]
            if not rows or tot is None or len(cells(rows[0])) < 7:
                continue
            par = self._parent(t, rows[0])
            used, plan = set(), []
            for tr in rows:
                nm = strip(text(cells(tr)[0]))
                hit = next((w for w in L if w not in used and (strip(w) in nm or nm in strip(w))), None)
                plan.append((tr, hit))
                if hit:
                    used.add(hit)
            for tr, hit in plan:
                if hit is None:
                    par.remove(tr)
            keep = [tr for tr, hit in plan if hit]
            tmpl = keep[-1] if keep else rows[-1]
            for w in L:
                if w in used:
                    continue
                nt = copy.deepcopy(tmpl)
                set_cell(cells(nt)[0], w)
                par.insert(list(par).index(tot), nt)
                plan.append((nt, w))
                keep.append(nt)
            tb, tp = sum(v["보통"] for v in L.values()), sum(v["우선"] for v in L.values())
            pct = lambda a, b: f"{a / b * 100:.2f}%" if b and a else "-"
            for tr, w in plan:
                if w is None:
                    continue
                v = L[w]
                cs = cells(tr)
                vals = [fmt_num(v["보통"]) if v["보통"] else "-", pct(v["보통"], tb), fmt_num(v["우선"]) if v["우선"] else "-",
                        pct(v["우선"], tp), fmt_num(v["보통"] + v["우선"]), pct(v["보통"] + v["우선"], tb + tp)]
                for c, x in zip(cs[1:7], vals):
                    set_cell(c, x)
            cs = cells(tot)
            for c, x in zip(cs[1:7], [fmt_num(tb) if tb else "-", "100.00%" if tb else "-", fmt_num(tp) if tp else "-",
                                      "100.00%" if tp else "-", fmt_num(tb + tp), "100.00%"]):
                set_cell(c, x)
            self.built = getattr(self, "built", set()) | {id(t)}
            self.issues.append(f"[주주] {when:%Y.%m.%d} 주주 표를 회사제시 자본금 현황({src})으로 채움 - 주주 이름은 확인")
            k = tables.index(t)
            for pt in tables[max(0, k - 3):k][::-1]:
                ptr = list(pt.iter("TR"))
                if len(ptr) >= 2 and re.search(r"발행\s*주식\s*수", text(pt)):
                    hd = [re.sub(r"\s", "", text(c)) for c in cells(ptr[0])]
                    vc = cells(ptr[1])
                    ix = next((n for n, h in enumerate(hd) if "발행주식수" in h), None)
                    iv = next((n for n, h in enumerate(hd) if "1주당" in h or "액면" in h), None)
                    ic = next((n for n, h in enumerate(hd) if "납입자본금" in h or h == "자본금"), None)
                    if ix is not None and ix < len(vc):
                        set_cell(vc[ix], fmt_num(tb + tp))
                        par_v = parse_num(text(vc[iv])) if iv is not None and iv < len(vc) else None
                        if par_v and ic is not None and ic < len(vc):
                            u = 1000 if "천원" in "".join(hd) + text(pt) else 1
                            set_cell(vc[ic], fmt_num((Decimal(tb + tp) * par_v / u).quantize(Decimal(1))))
                    break

    def fill_loans(self, tables):
        ""
        spc_dir = getattr(self, "spc_dir", None)
        if not spc_dir or os.environ.get("SPC_LOANS", "1") == "0":
            return
        import 차입금명부
        info = self.pool.info
        cur_L, src = 차입금명부.loans(spc_dir, info.get("당기말"))
        if not cur_L:
            return
        prv_L, _ = 차입금명부.loans(spc_dir, info.get("전기말")) if info.get("전기말") else (None, None)
        strip = lambda n: re.sub(r"\s|주식회사|\(주\d*\)|㈜|\(주\)", "", str(n))
        bs = sum((p["cur"] or 0) for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0 and re.search(r"차입금$", str(p["label"])) and not re.search(r"^\s*[ⅠⅡⅢⅣⅤ]", str(p["label"])))
        tot = sum(x["잔액"] or 0 for x in cur_L)
        if bs and abs(bs - tot) >= 1:
            self.issues.append(f"[확인] 차입금 장부({src}) 잔액 합 {tot:,.0f} ≠ 재무상태표 차입금 {bs:,.0f} - 차입금 명세 표는 손대지 않음")
            return
        for i, t in enumerate(tables):
            trs = list(t.iter("TR"))
            if len(trs) < 2:
                continue
            hd = [re.sub(r"\s|&cr;", "", text(c)) for c in cells(trs[0])]
            if "차입처" not in hd or not any("이자율" in h for h in hd) or not any("당기" in h for h in hd):
                continue
            col = lambda pat: next((n for n, h in enumerate(hd) if re.search(pat, h)), None)
            c_nm, c_dt, c_mt, c_rt, c_cur, c_prv = col(r"차입처"), col(r"차입일"), col(r"만기"), col(r"이자율"), col(r"당기"), col(r"전기")
            unit = table_unit(tables, i)
            body = [tr for tr in trs[1:] if cells(tr)]
            totr = next((tr for tr in body if re.search(r"합\s*계", text(cells(tr)[0]))), None)
            rows = [tr for tr in body if tr is not totr]
            if not rows:
                continue
            nc = len(cells(rows[0]))
            par = self._parent(t, rows[0])
            free = list(rows)
            plan = []
            for x in cur_L:
                pick = max(free, key=lambda tr: sim(strip(x["대주"]), strip(text(cells(tr)[c_nm if c_nm < len(cells(tr)) else 0]))), default=None)
                if pick is not None and sim(strip(x["대주"]), strip(text(cells(pick)[min(c_nm, len(cells(pick)) - 1)]))) >= 0.5:
                    free.remove(pick)
                    plan.append((pick, x))
                else:
                    nt = copy.deepcopy(rows[-1])
                    par.insert(list(par).index(totr) if totr is not None else len(list(par)), nt)
                    plan.append((nt, x))
            for tr in free:
                par.remove(tr)
            pv = lambda x: next((y["잔액"] for y in (prv_L or []) if y["대주"] == x["대주"] and y["구분"] == x["구분"]), 0)
            fd = lambda d: f"{d:%Y-%m-%d}" if isinstance(d, dt.datetime) else str(d or "")
            for tr, x in plan:
                cs = cells(tr)
                off = len(cs) - nc
                put = lambda c, v: set_cell(cs[c + off], v) if c is not None and 0 <= c + off < len(cs) else None
                if c_nm is not None and 0 <= c_nm + off < len(cs) and sim(strip(x["대주"]), strip(text(cs[c_nm + off]))) < 0.5:
                    put(c_nm, x["대주"])
                put(c_dt, fd(x["실행일"]))
                put(c_mt, fd(x["만기"]))
                if isinstance(x["이자율"], (int, float)):
                    put(c_rt, f"{x['이자율'] * 100:.2f}%")
                put(c_cur, fmt_num((Decimal(str(x["잔액"] or 0)) / unit).quantize(Decimal(1))))
                if c_prv is not None:
                    v = pv(x)
                    put(c_prv, fmt_num((Decimal(str(v)) / unit).quantize(Decimal(1))) if v else "-")
            self.built = getattr(self, "built", set()) | {id(t)}
            self.issues.append(f"[차입금] 차입금 명세 표를 회사제시 차입금 장부({src})로 채움 - 차입처 이름은 확인")

    def fill_related_capital(self, tables):
        ""
        spc_dir = getattr(self, "spc_dir", None)
        info = self.pool.info
        if not spc_dir or not info.get("당기말") or os.environ.get("SPC_RP_CAPITAL", "1") == "0":
            return
        import 주주명부
        t = next((x for x in tables if re.search(r"특수관계자", text(x)) and re.search(r"자본\s*납입", text(x))), None)
        if t is None:
            return
        trs = list(t.iter("TR"))
        if len(trs) < 4:
            return
        cur, src = 주주명부.flows(spc_dir, info.get("당기초") - dt.timedelta(days=1) if info.get("당기초") else info["전기말"], info["당기말"])
        prv, _ = 주주명부.flows(spc_dir, info.get("전기초") - dt.timedelta(days=1), info["전기말"]) if info.get("전기초") and info.get("전기말") else (None, None)
        if cur is None:
            return
        i = tables.index(t)
        unit = table_unit(tables, i)
        h1, h2 = cells(trs[0]), cells(trs[1])
        per = len(h1) - 1
        if per < 1 or len(h2) % per:
            return
        w = len(h2) // per
        for k, c in enumerate(h2):
            if k % w >= 2:
                trs[1].remove(c)
            else:
                set_cell(c, "자본납입" if k % w == 0 else "자본반환")
        for c in h1[1:]:
            c.attrib["COLSPAN"] = "2"
        body = [tr for tr in trs[2:] if cells(tr)]
        tot = next((tr for tr in body if re.search(r"합\s*계", text(cells(tr)[0]))), None)
        rows = [tr for tr in body if tr is not tot]
        strip = lambda n: re.sub(r"\s|주식회사|\(주\)|㈜", "", str(n))
        names = list(dict.fromkeys(list(cur) + list(prv or {})))
        par = self._parent(t, rows[0]) if rows else None
        if par is None:
            return
        tmpl = copy.deepcopy(rows[0])
        hit = {}
        for tr in rows:
            nm = strip(text(cells(tr)[0]))
            w_ = next((x for x in names if x not in hit and (strip(x) in nm or nm in strip(x))), None)
            if w_:
                hit[w_] = tr
            else:
                par.remove(tr)
        for x in names:
            if x not in hit:
                nt = copy.deepcopy(tmpl)
                set_cell(cells(nt)[0], x)
                par.insert(list(par).index(tot) if tot is not None else len(list(par)), nt)
                hit[x] = nt
        q = lambda v: fmt_num((Decimal(str(v)) / unit).quantize(Decimal(1))) if v else "-"
        sums = [0] * (2 * per)
        for x, tr in hit.items():
            cs = cells(tr)
            vals = []
            for d in ([cur, prv] if per >= 2 else [cur])[:per]:
                v = (d or {}).get(x, {"납입": 0, "반환": 0})
                vals += [v["납입"], v["반환"]]
            for c in cs[1 + 2 * per:]:
                tr.remove(c)
            for n_, (c, v) in enumerate(zip(cells(tr)[1:], vals)):
                set_cell(c, q(v))
                sums[n_] += v
        if tot is not None:
            for c in cells(tot)[1 + 2 * per:]:
                tot.remove(c)
            for c, v in zip(cells(tot)[1:], sums):
                set_cell(c, q(v))
        self.built = getattr(self, "built", set()) | {id(t)}
        self.issues.append(f"[특수관계자] 자본거래 표를 회사제시 자본금 현황({src})으로 채움 - 특수관계자 범위는 확인")

    def fill_from_prev_neighbors(self, tables):
        ""
        if os.environ.get("SPC_PREV_NEIGHBOR", "1") == "0":
            return
        wb = self.pool.wb
        rows = []
        for ws in wb.worksheets:
            if ws.title in ("BS", "IS", "CF", "정산표", "분개", "합잔"):
                continue
            for r in ws.iter_rows(max_row=min(ws.max_row, 600), values_only=True):
                r = tuple(v if not isinstance(v, (int, float)) or isinstance(v, bool) or (v == v and abs(v) != float("inf")) else None for v in r)
                r = tuple(None if isinstance(v, bool) else v for v in r)
                if any(isinstance(v, (int, float)) for v in r):
                    rows.append(r)
        if not rows:
            return
        nm = lambda x: re.sub(r"\s|\xa0|\(주\)|㈜|주식회사", "", str(x or ""))
        n = 0
        built = getattr(self, "built", set())
        for i, t in enumerate(tables):
            if self.kind.get(id(t)) or id(t) in built:
                continue
            g = grid(t)
            pc = period_columns(g) if g else None
            if not pc:
                continue
            (ca, cb), (pa, pb) = pc
            w = pa - ca
            if os.environ.get("SPC_LAND_PRICE_KEEP", "1") != "0" and self.annual is not None and re.search(r"공\s*시\s*지\s*가", " ".join(text(c) for tr, row in g[:2] for c, a, b in row)):

                hdr_ = {a for tr, row in g[:2] for c, a, b in row if re.search(r"공\s*시\s*지\s*가", text(c))}
                n_k = 0
                for tr, row in g[2:]:
                    for c, a, b in row:
                        if ca <= a <= cb and a in hdr_ and text(c).strip() in ("", "-"):
                            pcell = next((c2 for c2, a2, b2 in row if a2 == a + w), None)
                            if pcell is not None and parse_num(text(pcell)) and set_cell(c, text(pcell)):
                                n_k += 1
                if n_k:
                    self.issues.append(f"[확인] 표{i} 토지 공시지가 당기 {n_k}칸 = 전기말 공시지가(공시지가는 해마다 4월 - 바뀌었으면 고칠 것)")
                continue
            unit = table_unit(tables, i)
            prev_all = [parse_num(text(c)) for tr, row in g[1:] for c, a, b in row if pa <= a <= pb and parse_num(text(c))]
            lastname = ""
            for tr, row in g[1:]:
                labs = [nm(text(c)) for c, a, b in row if a < ca and text(c).strip()]
                if labs and len(labs) >= 2:
                    lastname = labs[0]
                keys = [k for k in labs + [lastname] if k and not re.search(r"합계|소계|계$", k)]
                if not keys:
                    continue
                for c, a, b in row:
                    if not (ca <= a <= cb) or text(c).strip() not in ("", "-"):
                        continue
                    pcell = next((c2 for c2, a2, b2 in row if a2 == a + w), None)
                    pv = parse_num(text(pcell)) if pcell is not None else None
                    if not pv:
                        continue
                    own = [k for k in labs if k and not re.search(r"합계|소계|계$", k)]
                    if text(c).strip() == "-" and os.environ.get("SPC_DASH_TOT_KEEP", "1") != "0":

                        tot_ = next((parse_num(text(c2)) for tr2, row2 in g[1:] if re.search(r"합\s*계", " ".join(text(x) for x, a3, b3 in row2[:2]))
                                     for c2, a2, b2 in row2 if a2 == a and parse_num(text(c2)) is not None), None)
                        det_ = [parse_num(text(c2)) for tr2, row2 in g[1:] if not re.search(r"합\s*계|소\s*계", " ".join(text(x) for x, a3, b3 in row2[:2]))
                                for c2, a2, b2 in row2 if a2 == a and parse_num(text(c2)) is not None]
                        if tot_ and det_ and sum(det_) == tot_:
                            continue
                    order = [r for r in rows if any(k in t_ or t_ in k for k in own for t_ in (nm(v) for v in r if isinstance(v, str)) if t_ and len(t_) >= 2)]
                    if not own:
                        continue
                    for r in order:
                        txt = [nm(v) for v in r if isinstance(v, str)]
                        if not any(k in t_ or t_ in k for k in keys for t_ in txt if t_ and len(t_) >= 2):
                            continue
                        SC = (Decimal(unit), Decimal(1), Decimal("0.001"))
                        hit = next(((j, sc) for j, v in enumerate(r) if isinstance(v, (int, float))
                                    for sc in SC if abs(Decimal(str(v)) / sc - pv) < 1), None)
                        if hit is None:
                            continue
                        idx, sc = hit

                        k = sum(1 for v in r if isinstance(v, (int, float)) and any(abs(Decimal(str(v)) / s_ - x) < 1 for x in prev_all for s_ in SC))
                        k = max(k, 1)

                        cand = [j for j in (idx - k, idx + k) if 0 <= j < len(r) and isinstance(r[j], (int, float))]
                        if not cand:
                            continue
                        raw = Decimal(str(r[cand[0]]))
                        import math
                        sc2 = min(SC, key=lambda s_: abs(math.log10(max(abs(raw / s_), Decimal("0.001"))) - math.log10(abs(pv))))
                        v = (raw / sc2).quantize(Decimal(1), rounding="ROUND_HALF_UP")
                        if abs(v) == abs(pv):
                            break
                        set_cell(c, fmt_num(v) if v else "-")
                        n += 1
                        break
            if True:
                start = 1
                for k_, (tr, row) in enumerate(g):
                    if k_ == 0:
                        continue
                    if re.search(r"합\s*계", " ".join(text(c) for c, a, b in row if a < ca)):
                        for c, a, b in row:
                            if ca <= a <= cb and text(c).strip() in ("", "-"):
                                vals = [parse_num(text(c2)) for tr2, row2 in g[start:k_] for c2, a2, b2 in row2 if a2 == a and parse_num(text(c2)) is not None]
                                if vals and any(vals):
                                    set_cell(c, fmt_num(sum(vals)))
                        start = k_ + 1
        if n:
            self.issues.append(f"[추론] 비어 있던 당기 칸 {n}곳을 조서에서 전기 숫자 옆 값으로 채움 - 확인")

    def _b_grade_block(self, b_path):
        ""
        import openpyxl
        try:
            import convert_A as _ca
            wb = openpyxl.load_workbook(_ca.as_xlsx(b_path), data_only=True)
        except Exception:
            return None
        for ws in wb:
            for r in range(1, min(ws.max_row, 200) + 1):
                vs = [re.sub(r"\s", "", str(ws.cell(r, c).value or "")) for c in range(1, 15)]
                if "거래처" in vs and "대손설정률" in vs:
                    c_g = vs.index("거래처") + 1
                    c_k = c_g - 1
                    c_r = vs.index("대손설정률") + 1
                    sub = [re.sub(r"\s", "", str(ws.cell(r + 1, c).value or "")) for c in range(1, 15)]
                    c_f = next((c + 1 for c, v in enumerate(sub) if v == "액면금액"), None)
                    if not c_f:
                        continue
                    out, kind = [], None
                    for rr in range(r + 2, r + 30):
                        g = ws.cell(rr, c_g).value
                        if not isinstance(g, str) or not g.strip():
                            break
                        kind = ws.cell(rr, c_k).value or kind
                        num = lambda c: ws.cell(rr, c).value if isinstance(ws.cell(rr, c).value, (int, float)) else 0
                        out.append((str(kind).strip(), g.strip(), ws.cell(rr, c_r).value, num(c_f), num(c_f + 1), num(c_f + 2)))
                    if out:
                        return out
        return None

    def new_allowance_table(self, tables):
        ""
        if os.environ.get("SPC_NEW_ALLOW", "1") == "0" or any("대손설정률" in text(t) for t in tables):
            return
        allow = sum(abs(p["cur"] or 0) for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0 and "대손충당금" in str(p["label"]))
        import inputs
        info = self.pool.info
        spc_dir = getattr(self, "spc_dir", None)
        if not spc_dir or not info.get("당기말"):
            return
        bc = os.environ.get("SPC_SRC_B") or inputs.pick("B", spc_dir, info["당기말"])[0]
        cur = self._b_grade_block(bc) if bc else None
        if not cur or not any(r[4] for r in cur):
            return
        bp = inputs.pick("B", spc_dir, info["전기말"])[0] if info.get("전기말") else None
        prv = self._b_grade_block(bp) if bp else None
        kinds = [k for k in dict.fromkeys(k for k, *_ in cur) if any(r[3] or r[4] for r in cur if r[0] == k) or
                 any(r[3] for r in (prv or []) if r[0] == k)]
        if not kinds:
            return
        anchor = next((t for t in tables if re.search(r"기\s*초\s*금\s*액|당기\s*변동", text(t)) and re.search(r"채|채권", " ".join(text(x) for x in tables[max(0, tables.index(t) - 3):tables.index(t)]))), None)
        unit_t = next((t for t in tables if re.fullmatch(r"\s*\(\s*단위\s*:\s*천원\s*\)\s*", text(t))), None)
        if anchor is None or unit_t is None:
            return

        labels = [re.sub(r"\s", "", text(cells(tr)[0])) for x in tables[max(0, tables.index(anchor) - 3):tables.index(anchor) + 1]
                  for tr in x.iter("TR") if cells(tr)]
        rename = lambda k: max(labels, key=lambda l: sim(l, k)) if labels and max(sim(l, k) for l in labels) >= 0.5 else k
        U = Decimal(1000)
        q = lambda v: fmt_num((Decimal(str(v)) / U).quantize(Decimal(1))) if v else "-"
        tot_exp = sum(r[4] for r in cur if r[0] in kinds)
        use_exp = abs(Decimal(str(tot_exp)) - allow) < 1000 or not any(r[5] for r in cur)

        tpl = next((t for t in tables if len(list(t.iter("TR"))) >= 3 and any(c.tag == "TH" for c in t.iter())
                    and any(c.tag == "TD" for c in t.iter()) and re.search(r"단위\s*:\s*천원", text(tables[max(0, tables.index(t) - 1)]))), None)
        th0 = next((c for c in tpl.iter() if c.tag == "TH"), None) if tpl is not None else None
        td0 = next((c for c in tpl.iter() if c.tag == "TD"), None) if tpl is not None else None
        if th0 is None or td0 is None:
            return
        def cell(tag_src, txt, **attr):
            c = copy.deepcopy(tag_src)
            for k_ in ("ROWSPAN", "COLSPAN", "WIDTH"):
                c.attrib.pop(k_, None)
            c.attrib.update({k_: str(v) for k_, v in attr.items()})
            c.text = txt
            for ch in list(c):
                c.remove(ch)
            return c
        nt = ET.Element("TABLE", dict(tpl.attrib))
        head, body = ET.SubElement(nt, "THEAD"), ET.SubElement(nt, "TBODY")
        r1 = ET.SubElement(head, "TR")
        for txt, at in (("구 분", {"ROWSPAN": 2}), ("거래처", {"ROWSPAN": 2}), ("대손설정률", {"ROWSPAN": 2}), ("당기말", {"COLSPAN": 3}), ("전기말", {"COLSPAN": 3})):
            r1.append(cell(th0, txt, **at))
        r2 = ET.SubElement(head, "TR")
        for txt in ("액면금액", "대손예상액", "대손충당금") * 2:
            r2.append(cell(th0, txt))
        sums = [0] * 6
        for k in kinds:
            rows = [r for r in cur if r[0] == k]
            for n, (kk, grade, rate, face, exp, al) in enumerate(rows):
                tr = ET.SubElement(body, "TR")
                if n == 0:
                    tr.append(cell(td0, rename(k), ROWSPAN=len(rows), ALIGN="CENTER"))
                tr.append(cell(td0, grade, ALIGN="CENTER"))
                tr.append(cell(td0, f"{rate * 100:.2f}%" if isinstance(rate, (int, float)) and rate else "-", ALIGN="CENTER"))
                al_ = exp if use_exp else al
                pv = next((r for r in (prv or []) if r[0] == k and r[1] == grade), (0, 0, 0, 0, 0, 0))
                vals = [face, exp, al_, pv[3], pv[4], pv[5]]
                for m, v in enumerate(vals):
                    tr.append(cell(td0, q(v), ALIGN="RIGHT"))
                    sums[m] += v
        tr = ET.SubElement(body, "TR")
        tr.append(cell(td0, "합 계", COLSPAN=3, ALIGN="CENTER"))
        for v in sums:
            tr.append(cell(td0, q(v), ALIGN="RIGHT"))
        par = self._parent(self.root, anchor)
        pos = list(par).index(anchor)
        par.insert(pos + 1, copy.deepcopy(unit_t))
        par.insert(pos + 2, nt)
        self.issues.append(f"[새 표] 이번 기 대손충당금이 새로 생겨 작성자 B 세부명세({os.path.basename(bc)})로 대손설정 표를 만듦 - 위치·문구(주석 제목) 확인")

    def period_phrases(self):
        ""
        last, n = None, 0
        reps = [(r"당반기말(\s*)현재", r"당반기말 및 전기말\1현재"), (r"당분기말(\s*)현재", r"당분기말 및 전기말\1현재"), (r"당기말(\s*)현재", r"당기말 및 전기말\1현재"),
                (r"당반기(\s*)중", r"당반기 및 전반기\1중"), (r"당분기(\s*)중", r"당분기 및 전분기\1중"), (r"당기(\s*)중", r"당기 및 전기\1중")]
        for e in self.root.iter():
            if e.tag == "TABLE":
                g = grid(e)
                pcs = period_columns(g) if g else None
                if pcs and len(pcs) >= 2 and last is not None:
                    el, attr = last
                    v = getattr(el, attr) or ""
                    if "전" not in re.sub(r"당", "", v)[:0] and not re.search(r"및\s*전", v):
                        nv = v
                        for a_, b_ in reps:
                            nv2 = re.sub(a_, b_, nv, count=1)
                            if nv2 != nv:
                                nv = nv2
                                break
                        if nv != v:
                            setattr(el, attr, nv)
                            n += 1
                if not re.fullmatch(r"\s*\(?\s*단\s*위\s*[:：]?\s*\S*\s*\)?\s*", text(e)):
                    last = None
                continue
            if e.tag in ("TD", "TH", "TE", "TU"):
                continue
            for attr in ("text",):
                v = getattr(e, attr)
                if v and re.search(r"당(반|분)?기(말)?\s*(현재|중)", v):
                    last = (e, attr)
        if n:
            self.issues.append(f"[문구] 전기 열을 만든 표 앞 기간 문구 {n}곳에 '및 전기(말)' 넣음")

    def text_dates(self, tables):
        ""
        if os.environ.get("SPC_TEXT_DATES", "1") == "0":
            return
        info = self.pool.info
        ce, pe, pd_ = info.get("당기말"), info.get("전기말"), info.get("전기처분일")
        k = lambda d: f"{d.year:04d}년 {d.month:02d}월 {d.day:02d}일"
        n = 0
        if ce and pe:
            pat = re.compile(r"(제\s*\d+\s*\((당|전)\)\s*기\s*)(\d{4}\s*년\s*\d{1,2}\s*월\s*\d{1,2}\s*일)(\s*현재)")
            for el in self.root.iter():
                for attr in ("text", "tail"):
                    v = getattr(el, attr)
                    if v and "현재" in v and pat.search(v):
                        nv = pat.sub(lambda m: m.group(1) + k(ce if m.group(2) == "당" else pe) + m.group(4), v)
                        if nv != v:
                            setattr(el, attr, nv)
                            n += 1
        profit = any(re.match(r"^\s*Ⅰ\.\s*미처분이익잉여금", text(cells(tr)[0])) and any((parse_num(text(c)) or 0) > 0 for c in cells(tr)[1:2] + cells(tr)[2:3])
                     for t in tables for tr in t.iter("TR") if cells(tr))
        for t in tables:
            for tr in t.iter("TR"):
                cs = cells(tr)
                for j, c in enumerate(cs):
                    lab = re.sub(r"\s", "", text(c))
                    if lab in ("처리예정일", "처분예정일"):
                        want = "처분예정일" if profit else "처리예정일"
                        if lab != want:
                            set_cell(c, want)
                            n += 1
                    if lab in ("처리확정일", "처분확정일") and pd_ and j + 1 < len(cs) and re.search(r"\d{4}\s*년", text(cs[j + 1])):
                        if text(cs[j + 1]).strip() != k(pd_):
                            set_cell(cs[j + 1], k(pd_))
                            n += 1
        DT_ = re.compile(r"(\d{4})\s*[년.\-]\s*(\d{1,2})\s*[월.\-]\s*(\d{1,2})")
        for t in tables:
            for tr in t.iter("TR"):
                cs = cells(tr)
                for j, c in enumerate(cs[:-1]):
                    if re.sub(r"\s", "", text(c)) in ("처리예정일", "처분예정일") and ce:
                        m = DT_.search(text(cs[j + 1]))
                        if m:
                            try:
                                d0 = dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
                            except ValueError:
                                continue
                            if d0 <= ce:
                                set_cell(cs[j + 1], "○○○○년 ○○월 ○○일")
                                self.issues.append(f"[입력] 처분(처리)예정일이 결산일 이전({d0}) - 비워 둠, 사원총회 예정일 입력 필요")
                                n += 1
        for t in tables:
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if not trs or not ce:
                continue
            hd = [re.sub(r"\s", "", text(c)) for c in cells(trs[0])]
            if not any("만기" in h for h in hd) or "비고" not in hd:
                continue
            for tr in trs[1:]:
                cs = cells(tr)
                ds = [DT_.search(text(c)) for c in cs]
                ds = [dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))) for m in ds if m]
                last = cs[-1]
                if len(ds) >= 2 and max(ds) > ce and re.fullmatch(r"\s*상환(완료)?\s*", text(last)):
                    set_cell(last, "미상환")
                    n += 1
        if n:
            self.issues.append(f"[확인] 날짜 '현재'·처분계산서 예정일/확정일 {n}곳 바로잡음(당기말 {ce} 전기말 {pe} 전기처분일 {pd_}) - 확인")

    def cost_book_round(self, tables):
        ""
        if os.environ.get("SPC_COST_BOOK_ROUND", "1") == "0":
            return
        n = 0
        for i, t in enumerate(tables):
            try:
                if table_unit(tables, i) != 1000:
                    continue
            except Exception:
                continue
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            lab = lambda tr: re.sub(r"\s|&cr;", "", text(cells(tr)[0]))
            end = next((tr for tr in trs if lab(tr) in ("당기말", "기말", "당반기말", "당분기말")), None)
            cost = next((tr for tr in trs if lab(tr) == "취득원가"), None)
            accs = [tr for tr in trs if re.search(r"(상각|손상차손|감가상각)누계액", lab(tr))]
            if end is None or cost is None or trs.index(cost) < trs.index(end):
                continue
            ce, cc = cells(end)[1:], cells(cost)[1:]
            ca_ = [cells(tr)[1:] for tr in accs]
            if len(ce) != len(cc) or any(len(x) != len(cc) for x in ca_):
                continue
            for k, (e, c) in enumerate(zip(ce, cc)):
                ve, vc = parse_num(text(e)), parse_num(text(c))
                if ve is None or vc is None:
                    continue
                acc = sum(abs(parse_num(text(x[k])) or 0) for x in ca_)
                want = ve + acc
                if abs(vc - want) == 1:
                    set_cell(c, fmt_num(want))
                    n += 1
        if n:
            self.issues.append(f"[끝전] 천원 변동표 취득원가 {n}칸을 당기말 + 누계액에 맞춤(원 단위 반올림 끝전 1)")

    def mech_fixes(self, tables):
        ""
        if os.environ.get("SPC_MECH_FIX", "1") == "0":
            return
        n9 = n6 = 0
        for t in tables:
            if re.search(r"감사참여|인원수|투입시간|감사업무", text(t)[:400]):
                continue
            for tr in t.iter("TR"):
                cs = cells(tr)
                for cel in cs[1:]:
                    raw = text(cel)
                    core = raw.strip(" \xa0\t")
                    if core in ("0", "0.0"):
                        set_cell(cel, "-")
                        n6 += 1
                        continue
                    m = re.fullmatch(r"(\()?(-)?(\d{4,})(\))?", core)
                    if m and not re.fullmatch(r"(19|20)\d\d", m.group(3)):
                        v = Decimal(m.group(3)) * (-1 if (m.group(1) or m.group(2)) else 1)
                        set_cell(cel, fmt_num(v))
                        n9 += 1
        for kd in ("IS", "BS"):
            st = next((x for x in tables if self.kind.get(id(x)) == kd), None)
            if st is None or os.environ.get("SPC_SUBTOTAL_FILL", "1") == "0":
                continue
            g = grid(st)
            pcs = period_columns(g)
            if not pcs:
                continue
            for (pa_, pb_) in pcs:
                for k_, (tr, row) in enumerate(g):
                    lab = row_label(row, 1).strip()
                    if not re.match(r"^\s*[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.", lab) or re.search(r"손익|이익|손실|총계", lab):
                        continue
                    hc = next((c for c, a_, b_ in row if a_ == pb_ and pb_ != pa_), None)
                    if hc is None or text(hc).strip() not in ("", "-"):
                        continue
                    vals, j = [], k_ + 1
                    while j < len(g) and re.match(r"^\s*\d+\.", row_label(g[j][1], 1).strip()):
                        c_ = next((c for c, a_, b_ in g[j][1] if a_ == pa_), None)
                        vals.append(parse_num(text(c_)) if c_ is not None else None)
                        j += 1
                    if vals and all(v is not None for v in vals) and sum(vals):
                        set_cell(hc, fmt_num(sum(vals)))
                        n9 += 1
        for t in tables:
            if os.environ.get("SPC_INDIRECT_TOTAL", "1") == "0":
                break
            g = grid(t)
            if not g or not any(re.search(r"현금\s*(의\s*)?유출이\s*없는", row_label(r, 1)) for tr, r in g):
                continue
            pcs = period_columns(g)
            if not pcs:
                continue
            rows = {}
            for tr, r in g:
                m = re.match(r"^\s*(\d+)\.", row_label(r, 1))
                if m:
                    rows[int(m.group(1))] = r
            tot = next((r for tr, r in g if re.search(r"영업활동.*(창출|현금흐름)", row_label(r, 1)) and re.match(r"^\s*\d+\.", row_label(r, 1))), None)
            if tot is None or not all(k in rows for k in (1, 2, 3, 4)):
                continue
            for (pa_, pb_) in pcs:
                cell = lambda r: next((c for c, a_, b_ in r if a_ == pa_), None)
                vs = [parse_num(text(cell(rows[k]))) if cell(rows[k]) is not None else None for k in (1, 2, 3, 4)]
                vs = [0 if (v is None and cell(rows[k]) is not None and text(cell(rows[k])).strip() in ("-", "")) else v for v, k in zip(vs, (1, 2, 3, 4))]
                tc = cell(tot)
                if tc is None or any(v is None for v in vs):
                    continue
                want = vs[0] + vs[1] - abs(vs[2]) + vs[3]
                cur = parse_num(text(tc))
                if (pa_, pb_) == pcs[0] and cur is not None and cur == want and os.environ.get("SPC_INDIRECT_LR", "1") != "0" \
                        and table_unit(tables, tables.index(t)) != 1:

                    op = next((p for p in self.pool.pairs if p["sheet"] == "CF" and p["cur"]
                               and re.search(r"영업활동으로\s*인한\s*현금흐름", str(p["label"]))), None)
                    tgt = (Decimal(str(op["cur"])) / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP") if op else None
                    d = (tgt - cur) if tgt is not None else 0
                    if d and abs(d) <= 2:
                        leaves = []
                        sec = None
                        for tr_, r_ in g:
                            lab_ = row_label(r_, 1).strip()
                            m_ = re.match(r"^(\d+)\.", lab_)
                            if m_:
                                sec = int(m_.group(1))
                                continue
                            c_ = cell(r_)
                            w_ = self.won.get(id(c_)) if c_ is not None else None
                            if w_ is None and c_ is not None and re.match(r"^[가-하]\.", lab_):
                                try:
                                    w_ = self.delta_rule(lab_, 1) if DELTA.search(lab_) else self._indirect_line(lab_, 1)
                                except Exception:
                                    w_ = None
                            if sec in (2, 3, 4) and re.match(r"^[가-하]\.", lab_) and w_ not in (None, 0):
                                sg = -1 if sec == 3 else 1
                                exact = Decimal(str(w_)) / 1000
                                shown = parse_num(text(c_))
                                if shown is None:
                                    continue

                                leaves.append((abs((Decimal(shown) + sg * d) - abs(exact) * (1 if shown >= 0 else -1)), sec, c_, shown, sg))
                        if leaves:
                            l4 = [x for x in leaves if x[1] == 4]
                            _, sec_, c_, shown, sg = l4[0] if l4 else min(leaves, key=lambda x: x[0])
                            set_cell(c_, fmt_num(Decimal(shown) + sg * d))
                            hc_ = cell(rows[sec_])
                            hv = parse_num(text(hc_)) if hc_ is not None else None
                            if hv is not None:
                                set_cell(hc_, fmt_num(Decimal(hv) + sg * d))
                            set_cell(tc, fmt_num(tgt))
                            self.issues.append(f"[고침] 간접법 주석 천원 끝전: 합계를 현금흐름표 영업활동 현금흐름 {fmt_num(tgt)}에 맞추고 끝전 {fmt_num(d)}을 한 줄에서 조정")
                            n9 += 1
                            continue
                if cur is not None and abs(cur - want) >= 1 and abs(cur - want) <= 3:
                    set_cell(tc, fmt_num(want) if want else "-")
                    n9 += 1
                elif cur is not None and abs(cur - want) > 3:
                    self.issues.append(f"[확인] 간접법 주석: '영업활동에서 창출된 현금' {fmt_num(cur)} ≠ 1+2−3+4 = {fmt_num(want)} (차이 {fmt_num(cur - want)}) - 위 항목 줄(자산·부채 증감 등)이 빠졌거나 틀림")
        cf = next((x for x in tables if self.kind.get(id(x)) == "CF"), None)
        if cf is not None:
            g = grid(cf)
            pcs = period_columns(g)
            if pcs:
                (ca, cb), (pa, pb) = pcs
                for tr, row in g:
                    if not re.match(r"^\s*[가-하]\.", row_label(row, 1).strip()):
                        continue
                    first = [c for c, a_, b_ in row if a_ in (ca, pa)]
                    if any(text(c).strip() for c in first):
                        for c in first:
                            if not text(c).strip():
                                set_cell(c, "-")
                                n6 += 1
        if cf is not None and os.environ.get("SPC_CF_CHILD_ZERO", "1") != "0":
            g = grid(cf)
            pcs = period_columns(g)
            if pcs:
                ca, cb = pcs[0]
                first = lambda row: next((c for c, a_, b_ in row[1:] if ca <= a_ <= cb), None)
                k = 0
                while k < len(g):
                    lab = row_label(g[k][1], 1).strip()
                    hc = first(g[k][1]) if re.match(r"^\d+\.", lab) else None
                    if hc is not None and text(hc).strip() in ("-", "0"):
                        j = k + 1
                        kids = []
                        while j < len(g) and re.match(r"^[가-하]\.", row_label(g[j][1], 1).strip()):
                            kids.append(first(g[j][1]))
                            j += 1
                        vals = [parse_num(text(c)) for c in kids if c is not None]
                        if len(kids) == 1 and vals and vals[0]:
                            set_cell(kids[0], "-")
                            self.issues.append(f"[고침] 현금흐름표 '{row_label(g[k + 1][1], 1).strip()[:20]}': 소계가 '-'라 '-'로(값 추적이 다른 계정을 집음)")
                        k = j
                        continue
                    k += 1
        if n6 or n9:
            self.issues.append(f"[고침] 리뷰 기계 지적: 쉼표 {n9}칸·'0'·빈칸→'-' {n6}칸")

    def cf_outflow_sign(self, tables):
        ""
        if os.environ.get("SPC_CF_OUT_SIGN", "1") == "0":
            return
        t = next((x for x in tables if self.kind.get(id(x)) == "CF"), None) or \
            next((x for x in tables if len(re.findall(r"현금유출액", text(x))) >= 2 and re.search(r"기말의\s*현금", text(x))), None)
        if t is None:
            return
        trs = [tr for tr in t.iter("TR") if cells(tr)]
        outs = [k for k, tr in enumerate(trs) if re.search(r"현금유출액", text(cells(tr)[0]))]
        vals = lambda tr: [(c, parse_num(text(c))) for c in cells(tr)[1:] if parse_num(text(c))]
        pos = sum(1 for k in outs for c, v in vals(trs[k]) if v > 0)
        neg = [(k, c, v) for k in outs for c, v in vals(trs[k]) if v < 0]
        if not neg or pos < len(neg):
            return
        for k, c, v in neg:
            set_cell(c, fmt_num(-v))
            j = k + 1
            while j < len(trs) and re.match(r"^\s*[가-하]\.", text(cells(trs[j])[0])):
                for c2, v2 in vals(trs[j]):
                    if v2 < 0 and abs(v2) <= abs(v):
                        set_cell(c2, fmt_num(-v2))
                j += 1
        self.issues.append(f"[부호] 현금흐름표 유출액 {len(neg)}칸을 양수 관행으로")

    def fund_equity_roll(self, tables):
        ""
        if os.environ.get("SPC_FUND_EQUITY", "1") == "0" or self.base_equity is None or "자변" not in self.pool.wb.sheetnames:
            return
        ws = self.pool.wb["자변"]
        DT = re.compile(r"(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일")
        rows = [[v for v in r] for r in ws.iter_rows(max_row=80, values_only=True)]
        heads = [(k, r) for k, r in enumerate(rows) if r and isinstance(r[0], str) and re.match(r"^\s*(III|Ⅲ|IV|Ⅳ|Ⅳ)\.?\s*$", r[0].strip())
                 and any(isinstance(v, str) and DT.search(v) for v in r[1:4])]
        dstr = lambda r: next(v for v in r[1:4] if isinstance(v, str) and DT.search(v))
        if len(heads) == 1 and os.environ.get("SPC_FUND_EQ_FIRST", "1") != "0":
            k3_ = heads[0][0]
            nxt = next(((k, r) for k, r in enumerate(rows) if k > k3_ and r and isinstance(r[0], str) and re.match(r"^\s*[IVⅠⅡⅢⅣⅤⅥ]+\.?\s*$", r[0].strip())
                        and any(isinstance(v, str) and DT.search(v) for v in r[1:4])), None)
            if nxt is not None:
                heads.append(nxt)
        if len(heads) != 2:
            return
        (k3, r3), (k4, r4) = heads
        hrow = next((r for r in rows[:k3] if r and any(isinstance(v, str) and re.sub(r"\s", "", v) == "총계" for v in r)), None)
        if hrow is None:
            return
        hn = [re.sub(r"\s", "", str(v or "")) for v in hrow]
        brs = [tr for tr in self.base_equity.iter("TR") if cells(tr)]
        bh = [re.sub(r"\s|&cr;", "", text(c)) for c in cells(brs[0])][1:]
        def wcol(h):
            if "자본금" in h or "원본" in h:
                return next((n for n, x in enumerate(hn) if x == "원본"), None)
            return next((n for n, x in enumerate(hn) if x == h or (h and h in x)), None)
        cols = [wcol(h) for h in bh]
        if any(c is None for c in cols):
            return
        def vals(r):
            return [r[c] if c < len(r) and isinstance(r[c], (int, float)) and not isinstance(r[c], bool) else 0 for c in cols]
        items = {}
        for r in rows[k3 + 1:k4]:
            nm = next((v for v in r[:4] if isinstance(v, str) and v.strip()), None) if r else None
            if nm and any(vals(r)):
                items[re.sub(r"\s", "", nm)] = vals(r)
        bt = self.base_equity
        brs = [tr for tr in bt.iter("TR") if cells(tr)]
        lab = lambda tr: text(cells(tr)[0])
        i3 = next((n for n, tr in enumerate(brs) if re.search(r"당기초", lab(tr))), None)
        i4 = next((n for n, tr in enumerate(brs) if re.search(r"당기말", lab(tr))), None)
        i1 = next((n for n, tr in enumerate(brs) if re.search(r"전기초", lab(tr))), None)
        i2 = next((n for n, tr in enumerate(brs) if re.search(r"전기말", lab(tr))), None)
        first = (i1 is None and i2 is None and i3 is not None and i4 is not None and i3 < i4
                 and os.environ.get("SPC_FUND_EQ_FIRST", "1") != "0")
        if not first and (None in (i1, i2, i3, i4) or not (i1 < i2 < i3 < i4)):
            return
        cur_blk = [copy.deepcopy(tr) for tr in brs[i3:i4 + 1]]
        prv_blk = [copy.deepcopy(tr) for tr in brs[i3:i4 + 1]]
        def relabel(tr, a, b, rom):
            c0 = cells(tr)[0]
            set_cell(c0, re.sub(r"^\s*[IVⅠⅡⅢⅣ]+\.", rom + ".", text(c0).replace(a, b), count=1))
        relabel(prv_blk[0], "당기초", "전기초", "Ⅰ")
        relabel(prv_blk[-1], "당기말", "전기말", "Ⅱ")
        if first:
            relabel(cur_blk[0], "당기초", "당기초", "Ⅲ")
            relabel(cur_blk[-1], "당기말", "당기말", "Ⅳ")
            tmpl = cur_blk[1] if len(cur_blk) > 2 else cur_blk[0]
            body = []
            for n_, (nm_, vv_) in enumerate(items.items(), 1):
                tr_ = copy.deepcopy(tmpl)
                set_cell(cells(tr_)[0], f"{n_}. {nm_}")
                body.append(tr_)
            cur_blk = [cur_blk[0]] + body + [cur_blk[-1]]
        ymd = lambda r: "%s.%02d.%02d" % tuple(int(x) for x in DT.search(dstr(r)).groups())
        for tr, r in ((cur_blk[0], r3), (cur_blk[-1], r4)):
            c0 = cells(tr)[0]
            set_cell(c0, re.sub(r"\d{4}\.\d\d\.\d\d", ymd(r), text(c0), count=1))
        def put(tr, vv):
            for c, v in zip(cells(tr)[1:], vv):
                set_cell(c, fmt_num(Decimal(str(round(v)))) if v else "-")
        put(cur_blk[0], vals(r3))
        put(cur_blk[-1], vals(r4))
        ok = True
        for tr in cur_blk[1:-1]:
            l = re.sub(r"^\s*\d+\.\s*|\s", "", lab(tr))
            if not l or l.startswith("("):
                if "기준가격" in l and vals(r4)[0]:
                    price = (Decimal(str(vals(r4)[-1])) / Decimal(str(vals(r4)[0])) * 1000).quantize(Decimal("0.01"), rounding="ROUND_HALF_UP")
                    c0 = cells(tr)[0]
                    set_cell(c0, re.sub(r":\s*[\d,.]*\s*원", f": {price:,.2f}원", text(c0), count=1))
                continue
            key = next((k for k in items if (("배당" in l or "분배" in l) and ("분배" in k or "배당" in k)) or ("순손익" in l and "순이익" in k) or l == k), None)
            if key is None:
                ok = False
                continue
            put(tr, items[key])
        if not ok:
            self.issues.append("[확인] 펀드 자본변동표 당기 묶음: 조서 자변에서 못 찾은 줄이 있어 그 줄은 직전 값 그대로")
        t = next((x for x in tables if "자본금" in re.sub(r"\s", "", " ".join(text(c) for tr in list(x.iter("TR"))[:1] for c in cells(tr)))), None)
        if t is None:
            return
        trs = [tr for tr in t.iter("TR") if cells(tr)]
        par = self._parent(t, trs[1])
        for tr in trs[1:]:
            self._parent(t, tr).remove(tr)
        for tr in prv_blk + cur_blk:
            par.append(tr)
        self.built = getattr(self, "built", set()) | {id(t)}
        self.issues.append("[굴림] 펀드 자본변동표: 직전 당기 묶음 → 전기, 당기 묶음 = 조서 자변 Ⅲ~Ⅳ")

    def re_full_dividend(self, tables):
        ""
        if os.environ.get("SPC_RE_DIVIDEND", "1") == "0" or not getattr(self, "spc_dir", None):
            return
        t = next((x for x in tables if any("이익잉여금처분액" in re.sub(r"\s", "", text(cells(tr)[0])) for tr in x.iter("TR") if cells(tr))), None)
        if t is None:
            return
        trs = [tr for tr in t.iter("TR") if cells(tr)]
        rk = lambda pat: next((tr for tr in trs if re.search(pat, re.sub(r"\s|&cr;", "", text(cells(tr)[0])))), None)
        r1, r2, r3 = rk(r"^Ⅰ\.미처분이익잉여금"), rk(r"^Ⅱ\.이익잉여금처분액"), rk(r"^Ⅲ\.차기이월")
        if None in (r1, r2, r3):
            return
        nz = lambda tr: [parse_num(text(c)) for c in cells(tr)[1:] if parse_num(text(c)) is not None]
        v1, v2 = nz(r1), nz(r2)
        if not v1 or v1[0] <= 0 or (v2 and v2[0]):
            return
        import glob as _g
        hist = 0
        for f in _g.glob(os.path.join(_g.escape(self.spc_dir), "**", "*.dsd"), recursive=True):
            if re.search(r"사업보고서|반기보고서|분기보고서", os.path.basename(f)):
                continue
            try:
                _, x = load_dsd(f)
            except Exception:
                continue
            for tb in x.iter("TABLE"):
                rows_ = [(re.sub(r"\s|&cr;", "", text(cells(tr)[0])), [parse_num(text(c)) for c in cells(tr)[1:] if parse_num(text(c)) is not None]) for tr in tb.iter("TR") if cells(tr)]
                a = next((v for l, v in rows_ if l.startswith("Ⅰ.미처분이익잉여금") and v), None)
                b = next((v for l, v in rows_ if l.startswith("Ⅱ.이익잉여금처분액") and v), None)
                if a and b and a[0] > 0 and abs(a[0] - b[0]) < 1:
                    hist += 1
        if not hist:
            self.issues.append("[확인] 이익잉여금처분: 미처분이익잉여금이 있으나 예전 처분 전례를 못 찾아 처분액 비워 둠")
            return
        amt = v1[0]
        def first_num_cell(tr):
            return next((c for c in cells(tr)[1:] if parse_num(text(c)) is not None or text(c).strip() in ("", "-")), None)
        c2 = next((c for c in cells(r2)[1:] if parse_num(text(c)) is not None), None)
        c3 = next((c for c in cells(r3)[1:] if parse_num(text(c)) is not None), None)
        if c2 is None or c3 is None:
            return
        set_cell(c2, fmt_num(amt))
        set_cell(c3, "-")
        tmpl = rk(r"^2\.") or rk(r"^1\.")
        if tmpl is not None and not rk(r"^1\.배당금"):
            nt = copy.deepcopy(tmpl)
            ncs = cells(nt)
            set_cell(ncs[0], "1. 배당금")
            first = True
            for c in ncs[1:]:
                if parse_num(text(c)) is not None or text(c).strip() == "-":
                    set_cell(c, fmt_num(amt) if first else "-")
                    first = False
            par = self._parent(t, r2)
            par.insert(list(par).index(r2) + 1, nt)
        self.issues.append(f"[추론] 이익잉여금처분: 예전 보고서 {hist}번 미처분 전액 배당 → 이번 배당금 {fmt_num(amt)} - 이사회 결의 확인")
        n = self.pool.info.get("당기 기수")
        for i, tb in enumerate(tables):
            trs2 = [tr for tr in tb.iter("TR") if cells(tr)]
            if not trs2 or "배당을받을" not in re.sub(r"\s", "", " ".join(text(c) for c in cells(trs2[0]))) or not n:
                continue
            body = [tr for tr in trs2[1:] if re.search(r"제\s*\d+\s*기", text(cells(tr)[0]))]
            if not body or any(re.search(rf"제\s*{n}\s*기", text(cells(tr)[0])) for tr in body):
                break
            unit = table_unit(tables, i)
            v = amt if unit == 1 else (Decimal(amt) / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP")
            nt = copy.deepcopy(body[-1])
            cs = cells(nt)
            set_cell(cs[0], re.sub(r"제\s*\d+\s*기", f"제 {n} 기", text(cs[0]), count=1))
            nums_ = [c for c in cs[1:] if parse_num(text(c)) is not None]
            for c in nums_[-2:]:
                set_cell(c, fmt_num(v))
            par = self._parent(tb, body[-1])
            par.insert(list(par).index(body[-1]) + 1, nt)
            tot = next((tr for tr in trs2 if re.search(r"합\s*계", text(cells(tr)[0]))), None)
            allv = [parse_num(text([c for c in cells(tr)[1:] if parse_num(text(c)) is not None][-1])) for tr in body + [nt]]
            if tot is not None:
                cc = [c for c in cells(tot)[1:] if parse_num(text(c)) is not None]
                if cc:
                    set_cell(cc[-1], fmt_num(sum(allv)))
            else:
                tt = copy.deepcopy(nt)
                tcs = cells(tt)
                set_cell(tcs[0], "합 계")
                for c in tcs[1:]:
                    set_cell(c, "")
                set_cell(tcs[-1], fmt_num(sum(allv)))
                if len(tcs) > 2 and os.environ.get("SPC_DIV_TOTAL_MERGE", "1") != "0":
                    w = sum(int(c.attrib.get("WIDTH", "0") or 0) for c in tcs[:-1])
                    tcs[0].attrib["COLSPAN"] = str(sum(int(c.attrib.get("COLSPAN", "1") or 1) for c in tcs[:-1]))
                    if w:
                        tcs[0].attrib["WIDTH"] = str(w)
                    tcs[0].attrib["ALIGN"] = "CENTER"
                    for c in tcs[1:-1]:
                        tt.remove(c)
                par.insert(list(par).index(nt) + 1, tt)
            break

    def face_col_allowance(self, tables):
        ""
        if os.environ.get("SPC_FACE_COL", "1") == "0" or not getattr(self, "face_dash", False):
            return
        for t in tables:
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 4:
                continue
            sub = [re.sub(r"\s", "", text(c)) for c in cells(trs[1])]
            if "액면금액" not in sub or "장부금액" not in sub:
                continue
            face = [k for k, h in enumerate(sub) if h == "액면금액"]
            body = trs[2:]
            if any(len(cells(tr)) - 1 != len(sub) for tr in body):
                continue
            tot = next((tr for tr in body if re.search(r"합\s*계", text(cells(tr)[0]))), None)
            for tr in body:
                if re.search(r"대손충당금|할인", text(cells(tr)[0])):
                    for k in face:
                        set_cell(cells(tr)[k + 1], "-")
            if tot is not None:
                for k in face:
                    v = sum((parse_num(text(cells(tr)[k + 1])) or 0) for tr in body if tr is not tot)
                    set_cell(cells(tot)[k + 1], fmt_num(v) if v else "-")

    def fill_indirect_blanks(self, tables):
        ""
        if os.environ.get("SPC_INDIRECT_BLANK", "1") == "0" or self.sibling:
            return
        for ti, t in enumerate(tables):
            g = grid(t)
            if not g or not any(re.search(r"현금유출이\s*없는\s*비용", row_label(row, 1)) for tr, row in g):
                continue
            pcs = period_columns(g)
            if not pcs:
                continue
            unit = table_unit(tables, ti)
            (ca, cb) = pcs[0]
            cell_of = lambda row: next((c for c, a, b in row[1:] if ca <= a <= cb), None)
            filled = []
            for k, (tr, row) in enumerate(g):
                lab = row_label(row, 1).strip()
                c = cell_of(row)
                if c is None or text(c).strip() or not re.match(r"^[가-하]\.", lab):
                    continue
                nv = self._indirect_line(lab, unit)
                if nv is not None:
                    set_cell(c, fmt_num(nv))
                    filled.append(k)
            for k in filled:
                j = k
                while j > 0 and re.match(r"^[가-하]\.", row_label(g[j][1], 1).strip()):
                    j -= 1
                hc = cell_of(g[j][1])
                if hc is not None and not text(hc).strip():
                    kids, n = [], j + 1
                    while n < len(g) and re.match(r"^[가-하]\.", row_label(g[n][1], 1).strip()):
                        kids.append(parse_num(text(cell_of(g[n][1]))) if cell_of(g[n][1]) is not None else None)
                        n += 1
                    if kids and all(v is not None for v in kids):
                        set_cell(hc, fmt_num(sum(kids)))
            if filled:
                self.issues.append(f"[채움] 표{ti} 간접법 빈 줄 {len(filled)}개를 A로")

    def bond_book_rows(self, tables):
        ""
        if os.environ.get("SPC_BOND_BOOK", "1") == "0":
            return
        if os.environ.get("SPC_BOND_TOTAL", "1") != "0":
            for t in tables:
                trs = [tr for tr in t.iter("TR") if cells(tr)]
                if len(trs) < 3 or "발행일" not in re.sub(r"\s", "", " ".join(text(c) for c in cells(trs[0]))):
                    continue
                last = trs[-1]
                if "할인" not in text(cells(last)[0]) or any(re.search(r"합\s*계|장부\s*금액", text(cells(tr)[0])) for tr in trs):
                    continue
                bonds = [tr for tr in trs[1:-1] if "할인" not in text(cells(tr)[0])]
                dn = [parse_num(text(c)) for c in cells(last)[1:]]
                if not bonds or any(v is None for v in dn) or len(dn) < 1:
                    continue
                sums = []
                for j in range(len(dn)):
                    tot = Decimal(dn[j])
                    for tr in bonds:
                        bc = cells(tr)
                        nums = [c for c in bc[1:] if parse_num(text(c)) is not None and not re.search(r"%|-\d\d-|\.\d\d\.", text(c))]
                        if len(nums) < len(dn):
                            tot = None
                            break
                        tot += Decimal(parse_num(text(nums[len(nums) - len(dn) + j])))
                    sums.append(tot)
                if any(v is None for v in sums):
                    continue
                nt = copy.deepcopy(last)
                cs = cells(nt)
                set_cell(cs[0], "합 계")
                for c, v in zip(cs[1:], sums):
                    set_cell(c, fmt_num(v))
                par = self._parent(t, last)
                par.insert(list(par).index(last) + 1, nt)
                self.issues.append("[추가] 사채 명세 표 '합 계' 줄(사채 + 할인차금)")
        book = {}
        for t in tables:
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if not trs or "발행일" not in re.sub(r"\s", "", " ".join(text(c) for c in cells(trs[0]))):
                continue
            for k, tr in enumerate(trs):
                if not re.sub(r"\s", "", text(cells(tr)[0])).startswith("장부금액") or k < 2:
                    continue
                d, f = trs[k - 1], trs[k - 2]
                if "할인" not in text(cells(d)[0]):
                    continue
                cb, cd, cf = cells(tr), cells(d), cells(f)
                nb, nd = len(cb) - 1, len(cd) - 1
                vals = []
                for j in range(1, len(cb)):
                    jd, jf = len(cd) - (len(cb) - j), len(cf) - (len(cb) - j) - (len(cf) - len(cd) if len(cf) > len(cd) else 0)
                    jf = len(cf) - (len(cb) - j) - 2 if len(cf) > len(cd) else jf
                    vals.append((j, jd, jf))
                got = []
                for j, jd, jf in vals:
                    if text(cb[j]).strip() or not (0 < jd < len(cd)):
                        got.append(parse_num(text(cb[j])))
                        continue
                    fv = None

                    vd = parse_num(text(cd[jd]))
                    vf = parse_num(text(cf[jf])) if 0 <= jf < len(cf) else None
                    if vd is not None and vf is not None:
                        set_cell(cb[j], fmt_num(vf + vd))
                        got.append(vf + vd)
                    else:
                        got.append(None)
                nm = re.sub(r"\s|&cr;", "", text(cf[0]))
                book[nm] = got[-2:] if len(got) >= 2 else got
        if not book:
            return
        for t in tables:
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if not trs or "금융부채" not in text(cells(trs[0])[0]):
                continue
            for tr in trs:
                cs = cells(tr)
                for c0 in cs[:2]:
                    nm = re.sub(r"\s|&cr;", "", text(c0))
                    if nm in book and len(cs) >= 4:
                        cur, prv = book[nm][0], (book[nm][1] if len(book[nm]) > 1 else None)
                        blanks = [c for c in cs[cs.index(c0) + 1:] if not text(c).strip()]
                        if cur is not None and len(blanks) >= 2:
                            for c in blanks[:2]:
                                set_cell(c, fmt_num(cur))
                        break

    def fill_bond_face(self, tables):
        ""
        if os.environ.get("SPC_BOND_FACE", "1") == "0":
            return
        bonds = [p for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0 and p["cur"]
                 and re.search(r"사채$", str(p["label"])) and not re.search(r"할인|발행차금|^\s*[ⅠⅡⅢⅣⅤ]", str(p["label"]))]
        if len(bonds) != 1:
            return
        b = bonds[0]
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if not trs:
                continue
            hd = [re.sub(r"\s", "", text(c)) for c in cells(trs[0])]
            if "발행일" not in hd or not any("만기" in h for h in hd):
                continue
            ci = next((n for n, h in enumerate(hd) if re.search(r"당.*말|당기|당반기|당분기", h)), None)
            pi = next((n for n, h in enumerate(hd) if re.search(r"전.*말|전기", h)), None)
            if ci is None:
                continue
            body = [tr for tr in trs[1:] if not re.search(r"할인|발행차금|합\s*계|소\s*계", text(cells(tr)[0]))]
            blank = [tr for tr in body if len(cells(tr)) > ci and not text(cells(tr)[ci]).strip()]
            if len(body) != 1 or len(blank) != 1:
                continue
            unit = table_unit(tables, i)
            cs = cells(blank[0])
            set_cell(cs[ci], fmt_num(self.pool.cur_of(b, unit)))
            if pi is not None and len(cs) > pi and not text(cs[pi]).strip() and b.get("prev"):
                pv = b["prev"] if unit == 1 else (Decimal(b["prev"]) / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP")
                set_cell(cs[pi], fmt_num(pv))
            self.issues.append(f"[채움] 사채 명세 '{text(cs[0]).strip()[:12]}' 잔액을 A '{b['label']}'로")

    def fill_maturity(self, tables):
        ""
        if os.environ.get("SPC_MATURITY", "1") == "0":
            return
        mts = [t for t in tables if re.search(r"1\s*년\s*미만", text(t)) and re.search(r"5\s*년\s*초과", text(t))]
        if not mts:
            return
        info = self.pool.info
        BS = {re.sub(r"\s|^\d+\.", "", str(p["label"])): p for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0}
        import 차입금명부
        spc_dir = getattr(self, "spc_dir", None)
        for n, t in enumerate(mts[:2]):
            when = info.get("당기말") if n == 0 else info.get("전기말")
            if not when:
                continue
            i = tables.index(t)
            unit = table_unit(tables, i)
            trs = list(t.iter("TR"))
            body = [tr for tr in trs[1:] if cells(tr) and text(cells(tr)[0]).strip()]
            tot = next((tr for tr in body if re.search(r"합\s*계", text(cells(tr)[0]))), None)
            if tot is None and n == 1 and body:
                src = [tr for tr in list(mts[0].iter("TR"))[1:] if cells(tr) and text(cells(tr)[0]).strip()]
                par0 = self._parent(t, body[0])
                for tr in body:
                    par0.remove(tr)
                for tr in src:
                    par0.append(copy.deepcopy(tr))
                body = [tr for tr in list(t.iter("TR"))[1:] if cells(tr) and text(cells(tr)[0]).strip()]
                tot = next((tr for tr in body if re.search(r"합\s*계", text(cells(tr)[0]))), None)
            rows = [tr for tr in body if tr is not tot]
            if not rows or tot is None or len(cells(rows[0])) < 5:
                continue
            L = 차입금명부.loans(spc_dir, when)[0] if spc_dir else None
            def buckets(name):
                p = BS.get(re.sub(r"\s", "", name))
                if p is None:
                    return None
                v = (p["cur"] if n == 0 else p["prev"]) or 0
                if not v:
                    return [0, 0, 0]
                if "차입금" in name and L and abs(sum(x["잔액"] or 0 for x in L) - v) < 1:
                    b = [0, 0, 0]
                    for x in L:
                        yrs = ((x["만기"].date() if isinstance(x["만기"], dt.datetime) else when) - when).days / 365.0
                        b[0 if yrs <= 1 else 1 if yrs <= 5 else 2] += x["잔액"] or 0
                    return b
                return [0, v, 0] if re.search(r"장기|비유동|임대보증금", name) else [v, 0, 0]
            names = [re.sub(r"\s", "", text(cells(tr)[0])) for tr in rows]
            want = [k for k in BS if re.search(r"차입금$|사채$", k) and (BS[k]["cur"] if n == 0 else BS[k]["prev"]) and k not in names
                    and not re.match(r"^[ⅠⅡⅢⅣⅤ]", k)]
            par = self._parent(t, rows[0])
            for k in want:
                nt = copy.deepcopy(rows[-1])
                set_cell(cells(nt)[0], k)
                par.insert(list(par).index(tot), nt)
                rows.append(nt)
            sums = [0, 0, 0]
            for tr in rows:
                b = buckets(text(cells(tr)[0]))
                if b is None:
                    continue
                cs = cells(tr)
                for c, v in zip(cs[1:5], b + [sum(b)]):
                    set_cell(c, fmt_num((Decimal(str(v)) / unit).quantize(Decimal(1))) if v else "-")
                sums = [a + x for a, x in zip(sums, b)]
            for c, v in zip(cells(tot)[1:5], sums + [sum(sums)]):
                set_cell(c, fmt_num((Decimal(str(v)) / unit).quantize(Decimal(1))) if v else "-")
            self.built = getattr(self, "built", set()) | {id(t)}
            self.issues.append(f"[만기] {when:%Y.%m.%d} 금융부채 만기 표를 재무상태표·차입금 장부 만기로 채움")

    def bs_deficit_label(self, tables):
        ""
        if os.environ.get("SPC_DEFICIT_LABEL", "1") == "0":
            return
        t = next((x for x in tables if self.kind.get(id(x)) == "BS"), None) or next((x for x in tables if "자 본 총 계" in text(x) or "자본총계" in re.sub(r"\s", "", text(x))), None)
        if t is None:
            return
        for tr in t.iter("TR"):
            cs = cells(tr)
            if not cs:
                continue
            lab = text(cs[0])
            dual = re.search(r"결손금\s*\(\s*(미처분)?이익잉여금\s*\)", lab)
            if dual:
                vs = [parse_num(text(c)) for c in cs[1:] if parse_num(text(c)) is not None]
                if len(vs) >= 2 and all(v > 0 for v in vs) and os.environ.get("SPC_DEFICIT_SINGLE") == "1":
                    set_cell(cs[0], re.sub(r"\s*\(\s*(미처분)?이익잉여금\s*\)", "", lab, count=1))
                    self.issues.append("[이름] 두 기간 모두 결손이라 '(이익잉여금)' 뺌")
                continue
            if os.environ.get("SPC_DEFICIT_CHILD", "1") != "0" and re.search(r"^\s*\d+\.\s*미처분이익잉여금\s*\(\s*미처리결손금\s*\)", lab):

                nums = [(c, parse_num(text(c))) for c in cs[1:] if parse_num(text(c)) is not None]
                if nums and nums[0][1] < 0:
                    set_cell(cs[0], re.sub(r"미처분이익잉여금\s*\(\s*미처리결손금\s*\)", "미처리결손금(미처분이익잉여금)", lab))
                    for c, v in nums:
                        set_cell(c, fmt_num(-v) if v else "-")
                    self.issues.append("[이름] 재무상태표 세부 잉여금 줄이 결손이라 '미처리결손금(미처분이익잉여금)'으로(부호 뒤집음)")
                continue
            if not re.search(r"이익잉여금\s*\(\s*결손금\s*\)", lab):
                continue
            nums = [(c, parse_num(text(c))) for c in cs[1:] if parse_num(text(c)) is not None]
            if not nums or nums[0][1] >= 0:
                continue
            set_cell(cs[0], re.sub(r"이익잉여금\s*\(\s*결손금\s*\)", "결손금(이익잉여금)", lab))
            for c, v in nums:
                set_cell(c, fmt_num(-v) if v else "-")
            self.issues.append("[이름] 재무상태표 잉여금이 결손이라 '결손금(이익잉여금)'으로(부호 뒤집음)")

    def prior_block_dedup(self, tables):
        ""
        if self.annual is None or os.environ.get("SPC_PRIOR_DEDUP", "1") == "0":
            return
        hdr_of = lambda t: tuple(norm_label(text(c)) for tr in list(t.iter("TR"))[:1] for c in cells(tr))
        body_of = lambda t: [[text(c) for c in cells(tr)] for tr in list(t.iter("TR"))[1:]]
        keep = lambda t: re.search(r"주주명|수권주식수", " ".join(text(c) for tr in list(t.iter("TR"))[:1] for c in cells(tr)))
        par = {c: p for p in self.root.iter() for c in p}
        AT = list(self.annual.iter("TABLE"))
        for k, t in enumerate(tables):
            if not keep(t):
                continue
            unit_ = tables[k - 1] if k else None
            if unit_ is None or not re.search(r"<\s*전\s*기\s*말\s*>", (lead_text(par, t) or "") + " " + text(unit_)):
                continue
            if not re.search(r"단위", text(unit_)) or len(text(unit_)) > 60:
                unit_ = None
            grp = [t] + [x for x in tables[k + 1:k + 3] if keep(x) and not re.search(r"<", lead_text(par, x) or "")][:1]
            same, src = True, []
            for x in grp:
                cur_ = next((y for y in reversed(tables[:k - 1]) if hdr_of(y) == hdr_of(x)), None)
                ann_ = next((y for y in AT if hdr_of(y) == hdr_of(x)), None)
                if cur_ is None or ann_ is None:
                    same = None
                    break
                src.append((x, ann_))
                if body_of(ann_) != body_of(cur_):
                    same = False
            if same is None:
                continue
            if same:
                rm_ = ([unit_] if unit_ is not None else []) + grp
                first_ = rm_[0]
                pp0 = par.get(first_)
                if pp0 is not None:
                    kids_ = list(pp0)
                    for x in reversed(kids_[max(0, kids_.index(first_) - 2):kids_.index(first_)]):
                        if x.tag != "TABLE" and re.fullmatch(r"\s*(&cr;)*\s*<\s*전\s*기\s*말\s*>\s*(&cr;)*\s*", text(x) or ""):
                            rm_.insert(0, x)
                            break
                for x in rm_:
                    pp = par.get(x)
                    if pp is not None:
                        pp.remove(x)
                self.issues.append(f"[셋팅] 표{k} 자본금·주주 명세: 전기말(직전 연차 당기말)이 당반기말과 같아 <전기말> 묶음 뺌")
            else:
                for x, ann_ in src:
                    for tr_x, tr_a in zip(list(x.iter("TR"))[1:], list(ann_.iter("TR"))[1:]):
                        for cx, ca in zip(cells(tr_x), cells(tr_a)):
                            if text(cx) != text(ca):
                                set_cell(cx, text(ca))
                self.issues.append(f"[셋팅] 표{k} 자본금·주주 명세: <전기말> 묶음 = 직전 연차 당기말 값(당반기말과 달라 각각)")
            return

    def _labels_from_annual(self, i, g, ga, shift):
        ""
        SIG = re.compile(r"\d{4}-\d{2}|\d%|^\s*-?\s*$")
        body = lambda gg: [row for tr, row in gg[1:] if any(parse_num(text(c)) is not None for c, a, b in row)]
        bb, ab = body(g), body(ga)
        if not bb or len(bb) != len(ab) or shift < 0:
            return
        sig = lambda row, off: [re.sub(r"\s", "", text(c)) for c, a, b in row if a - off >= 1 and re.search(r"\d{4}-\d{2}|%", text(c))]
        plan = []
        for rb, ra in zip(bb, ab):
            if sig(rb, 0) != sig(ra, shift):
                return
            if not sig(rb, 0):
                continue
            lb = next(((c, a) for c, a, b in rb if a == 0), None)
            la = next((c for c, a, b in ra if a == shift), None)
            if lb is None or la is None or parse_num(text(la)) is not None or SIG.search(text(la)) or parse_num(text(lb[0])) is not None:
                return
            if norm_label(text(lb[0])) != norm_label(text(la)):
                plan.append((lb[0], text(la).strip()))
        if not plan or len(plan) > len(bb) // 2 + 1:
            return
        for c, new in plan:
            old = text(c).strip()
            set_cell(c, new)
            self.issues.append(f"[확인] 표{i} 줄 이름 '{old}' → 직전 연차 같은 줄 '{new}'(차입일·만기·이율 같음) - 이름 변경 사유 확인")

    def land_price_from_wp(self, tables):
        ""
        if os.environ.get("SPC_LAND_PRICE_WP", "1") == "0":
            return
        ce = self.pool.info.get("당기말")
        shs = [n for n in self.pool.wb.sheetnames if "공시지가" in n]
        if not ce or len(shs) != 1:
            return
        ws = self.pool.wb[shs[0]]
        nz = lambda v: re.sub(r"\s", "", str(v)) if v is not None else ""
        hdr = None
        for r in range(1, min(ws.max_row or 0, 60) + 1):
            vals = [ws.cell(r, c).value for c in range(1, 16)]
            if any(nz(v) == "소재지" for v in vals):
                sc = next(c for c, v in enumerate(vals, 1) if nz(v) == "소재지")
                yc = next((c for c, v in enumerate(vals, 1) if "공시지가" in nz(v) and re.search(rf"\(?{ce.year}[.\-년]", nz(v))), None)
                ac = next((c for c, v in enumerate(vals, 1) if nz(v).startswith("면적")), None)
                if yc:
                    hdr = (r, sc, yc, ac)
                break
        if not hdr:
            return
        r0, sc, yc, ac = hdr
        lk = lambda x: nz(re.sub(r"(\d+(?:-\d+)?)\s*[가-힣]{1,4}\s*$", r"\1", str(x).strip())) if os.environ.get("SPC_LAND_KEY", "1") != "0" \
            else nz(re.sub(r"\s*(대|전|답|임야|잡종지)\s*$", "", str(x).strip()))
        price, area = {}, {}
        for r in range(r0 + 1, min(ws.max_row or 0, r0 + 300) + 1):
            loc, v = ws.cell(r, sc).value, ws.cell(r, yc).value
            if isinstance(loc, str) and isinstance(v, (int, float)):
                k0 = lk(loc)
                if k0 not in price:
                    price[k0] = v
                    av = ws.cell(r, ac).value if ac else None
                    if isinstance(av, (int, float)) and av:
                        area[k0] = av
        if not price:
            return
        for i, t in enumerate(tables):
            if not (re.search(r"소\s*재\s*지", text(t)) and re.search(r"공시지가", text(t))):
                continue
            g = grid(t)
            if len(g) < 3:
                continue
            curs = [(a, b) for c, a, b in g[0][1] if CUR.search(text(c)) and not PRE.search(text(c))]
            if not curs:
                continue
            ca, cb = curs[0]
            pcol = next((a for c, a, b in g[1][1] if ca <= a <= cb and "공시지가" in nz(text(c))), None)
            if pcol is None:
                continue
            unit = table_unit(tables, i)
            n = 0
            colv = lambda: [(c, parse_num(text(c))) for tr, row in g[2:] for c, a, b in row if a == pcol
                            and not re.match(r"^합\s*계$", next((text(x).strip() for x, a2, b2 in row if a2 == 0), ""))]
            tot_c = next((c for tr, row in g[2:] if re.match(r"^합\s*계$", next((text(x).strip() for x, a2, b2 in row if a2 == 0), "")) for c, a, b in row if a == pcol), None)
            before_ok = tot_c is not None and parse_num(text(tot_c)) is not None and abs(sum(v or 0 for _, v in colv()) - parse_num(text(tot_c))) < 2
            acol = next((a for c, a, b in g[0][1] if re.search(r"면\s*적", text(c))), None)
            n_a = 0
            for tr, row in g[2:]:
                lab = next((text(c).strip() for c, a, b in row if a == 0), "")
                key_ = lk(lab) if lk(lab) in price else None
                cell = next((c for c, a, b in row if a == pcol), None)
                if key_ is None or cell is None:
                    continue
                v = (Decimal(str(price[key_])) / unit).quantize(Decimal(1), rounding="ROUND_HALF_UP")
                if set_cell(cell, fmt_num(v)):
                    n += 1
                ac_ = next((c for c, a, b in row if a == acol), None) if acol is not None else None
                if ac_ is not None and key_ in area and text(ac_).strip() in ("", "-") and os.environ.get("SPC_LAND_AREA", "1") != "0":
                    if set_cell(ac_, fmt_num(Decimal(str(area[key_])))):
                        n_a += 1
            if n_a:
                acs = [parse_num(text(c)) for tr, row in g[2:] for c, a, b in row if a == acol
                       and not re.match(r"^합\s*계$", next((text(x).strip() for x, a2, b2 in row if a2 == 0), ""))]
                atot = next((c for tr, row in g[2:] if re.match(r"^합\s*계$", next((text(x).strip() for x, a2, b2 in row if a2 == 0), "")) for c, a, b in row if a == acol), None)
                if atot is not None:
                    set_cell(atot, fmt_num(Decimal(str(sum(v_ or 0 for v_ in acs)))))
                self.issues.append(f"[셋팅] 표{i} 면적 빈칸 {n_a}칸 = 조서 '{shs[0]}' 면적")
            if n and before_ok:
                set_cell(tot_c, fmt_num(Decimal(str(sum(v or 0 for _, v in colv())))))
            if n:
                self.issues.append(f"[셋팅] 표{i} 당기 공시지가 {n}칸 = 조서 '{shs[0]}' {ce.year}년 기준 열(소재지로 짝)")

    def equity_roll4(self, tables):
        ""
        if self.sibling or self.annual is not None or getattr(self, "_eq_wp", False) or os.environ.get("SPC_EQ_ROLL4", "1") == "0":
            return
        if "자변" not in self.pool.wb.sheetnames:
            return
        _, broot = load_dsd(self.prior_path)
        base = next((x for x in broot.iter("TABLE") if grid(x) and self._is_equity(grid(x))), None)
        cur = next((x for x in tables if grid(x) and self._is_equity(grid(x))), None)
        if base is None or cur is None:
            return
        nz = lambda x: re.sub(r"\s|&cr;", "", x)
        btr = list(base.iter("TR"))
        lab = lambda tr: nz(text(cells(tr)[0])) if cells(tr) else ""
        mk = [k for k, tr in enumerate(btr) if re.match(r"^(Ⅰ|Ⅱ|Ⅲ|Ⅳ)\.", lab(tr))]
        if len(mk) != 4 or any(re.match(r"^(Ⅴ|Ⅵ)\.", lab(tr)) for tr in btr) or not re.search(r"당기초", lab(btr[mk[2]])) or not re.search(r"당기말", lab(btr[mk[3]])):
            return
        ncol = len(cells(btr[mk[3]]))
        ws = self.pool.wb["자변"]
        rows = [list(r) for r in ws.iter_rows(max_row=min(ws.max_row or 0, 200), max_col=12, values_only=True)]
        s3 = next((k for k, r in enumerate(rows) if any(isinstance(v, str) and re.search(r"당\s*기\s*초", v) for v in r[:3])), None)
        s4 = next((k for k, r in enumerate(rows) if k > (s3 or 0) and any(isinstance(v, str) and re.search(r"당\s*기\s*말", v) for v in r[:3])), None) if s3 is not None else None
        if s3 is None or s4 is None:
            return
        numc = lambda r: [v for v in r[3:] if isinstance(v, (int, float)) and not isinstance(v, bool)]
        if len(numc(rows[s4])) < ncol - 1:
            return
        vc = [j for j, v in enumerate(rows[s4]) if isinstance(v, (int, float)) and not isinstance(v, bool)][:ncol - 1]
        items = []
        for r in rows[s3 + 1:s4]:
            nm_ = next((v for v in r[:3] if isinstance(v, str) and v.strip()), None)
            vals = [r[j] if j < len(r) else None for j in vc]
            if nm_ and any(isinstance(v, (int, float)) and v for v in vals):
                items.append((re.sub(r"^\s*\d+\.\s*", "", nm_.strip()), vals))
        if table_unit(tables, tables.index(cur)) != 1:
            return
        fm = lambda v: fmt_num(Decimal(str(v))) if v else "-"
        new = copy.deepcopy(base)
        ntr = list(new.iter("TR"))
        par = {c: p for p in new.iter() for c in p}
        body_p = par.get(ntr[mk[0]])
        for tr in ntr[mk[0]:]:
            p_ = par.get(tr)
            if p_ is not None:
                p_.remove(tr)
        item_tpl = next((btr[k] for k in range(mk[2] + 1, mk[3]) if re.match(r"^\d+\.", lab(btr[k]))), None) or next((btr[k] for k in range(mk[0] + 1, mk[1]) if re.match(r"^\d+\.", lab(btr[k]))), None)
        if item_tpl is None or body_p is None:
            return
        out = []
        for k in range(mk[2], mk[3] + 1):
            tr = copy.deepcopy(btr[k])
            c0 = cells(tr)[0]
            t0 = text(c0)
            t1 = t0.replace("Ⅲ.", "Ⅰ.", 1).replace("Ⅳ.", "Ⅱ.", 1)
            t1 = re.sub(r"당(\s*)기(\s*)초", r"전\1기\2초", re.sub(r"당(\s*)기(\s*)말", r"전\1기\2말", t1))
            if t1 != t0:
                set_cell(c0, t1)
                self._keep_text = getattr(self, "_keep_text", []) + [(c0, t1)]
            out.append(tr)
        sep = next((btr[k] for k in range(mk[1] + 1, mk[2]) if not lab(btr[k])), None)
        if sep is not None:
            out.append(copy.deepcopy(sep))
        t3 = copy.deepcopy(btr[mk[2]])
        for j, c in enumerate(cells(t3)[1:], 1):
            set_cell(c, text(cells(btr[mk[3]])[j]) if j < len(cells(btr[mk[3]])) else "")
        out.append(t3)
        for n_, (nm_, vals) in enumerate(items, 1):
            tr = copy.deepcopy(item_tpl)
            cs = cells(tr)
            set_cell(cs[0], f"{n_}. {nm_}")
            for j, v in enumerate(vals, 1):
                if j < len(cs):
                    set_cell(cs[j], fm(v))
            out.append(tr)
        t4 = copy.deepcopy(btr[mk[3]])
        for j, c in enumerate(cells(t4)[1:], 1):
            v = rows[s4][vc[j - 1]] if j - 1 < len(vc) else None
            set_cell(c, fm(v))
        out.append(t4)
        for tr in out:
            body_p.append(tr)
        for ch_ in list(cur):
            cur.remove(ch_)
        for ch_ in list(new):
            cur.append(ch_)
        self._eq_roll4 = True
        self.issues.append(f"[셋팅] 자본변동표(네 표시 꼴): 전기 묶음 = 기준 보고서 당기 묶음, 당기 묶음 = 조서 자변(변동 {len(items)}줄) - 확인")

    def interim_equity_from_base(self, tables):
        ""
        if self.annual is None or self.sibling or os.environ.get("SPC_INT_EQ_BASE", "1") == "0":
            return
        _, broot = load_dsd(self.prior_path)
        base = next((x for x in broot.iter("TABLE") if grid(x) and self._is_equity(grid(x))), None)
        cur = next((x for x in tables if grid(x) and self._is_equity(grid(x))), None)
        if base is None or cur is None:
            return
        nz = lambda x: re.sub(r"\s|&cr;", "", x)
        lab = lambda tr: nz(text(cells(tr)[0])) if cells(tr) else ""
        btr, ctr = list(base.iter("TR")), list(cur.iter("TR"))
        blabs, clabs = [lab(tr) for tr in btr], [lab(tr) for tr in ctr]
        QW = r"당\s*(분|반)\s*기"
        if any(re.match(r"^(Ⅳ|IV)\.", l) for l in blabs) or not any(re.search(QW + "초", l) for l in blabs):
            return
        k4 = next((k for k, l in enumerate(clabs) if re.match(r"^(Ⅳ|IV)\.", l)), None)
        if k4 is None or not any(re.search(r"전기초|전기말", l) for l in clabs[:k4]):
            return
        bh = [nz(text(c)) for c in cells(btr[0])]
        ch = [nz(text(c)) for c in cells(ctr[0])]
        cmap = {}
        for j, h in enumerate(ch):
            if j == 0:
                continue
            if h not in bh:
                return
            cmap.setdefault(bh.index(h), []).append(j)
        tpl = next((tr for tr in btr[1:] if len(cells(tr)) == len(bh) and any(parse_num(text(c)) is not None for c in cells(tr)[1:])), None)
        if tpl is None:
            return
        new = copy.deepcopy(base)
        for tr in new.iter("TR"):
            cs = cells(tr)
            if cs:
                t0 = text(cs[0])
                t1 = re.sub(r"당(\s*)(분|반)(\s*)기", r"전\1\2\3기", t0)
                if t1 != t0:
                    set_cell(cs[0], t1)
                    self._keep_text = getattr(self, "_keep_text", []) + [(cs[0], t1)]
        body_parent = None
        for tr in new.iter("TR"):
            pass
        last_tr = list(new.iter("TR"))[-1]
        par = {c: p for p in new.iter() for c in p}
        body_parent = par.get(last_tr)
        for tr in ctr[k4:]:
            cs = cells(tr)
            nt = copy.deepcopy(tpl)
            ncs = cells(nt)
            set_cell(ncs[0], re.sub(r"당\s*기\s*(초|말)", lambda m: ("당분기" if "분" in " ".join(blabs) else "당반기") + m.group(1), text(cs[0])))
            for bj, cjs in cmap.items():
                vals = [parse_num(text(cs[j])) for j in cjs if j < len(cs)]
                if all(v is None for v in vals):
                    set_cell(ncs[bj], "" if not any(text(cs[j]).strip() for j in cjs if j < len(cs)) else text(cs[cjs[0]]))
                else:
                    tot = sum(v or 0 for v in vals)
                    set_cell(ncs[bj], fmt_num(Decimal(str(tot))) if tot else "-")
            body_parent.append(nt)
        for ch_ in list(cur):
            cur.remove(ch_)
        for ch_ in list(new):
            cur.append(ch_)
        cur.attrib.clear()
        cur.attrib.update(new.attrib)
        self.issues.append("[반기] 자본변동표 비교 묶음 = 기준 보고서(전기 같은 분기)의 당분기 묶음(전분기로 이름 바꿈), 당기 묶음은 조서 자변 - 기간형(IS) 비교, 확인")

    def roll_marker_pairs(self, tables):
        ""
        par = {c: p for p in self.root.iter() for c in p}
        def lead(t):
            p = par.get(t)
            if p is None:
                return ""
            kids = list(p)
            i = kids.index(t)
            return " ".join(text(k) for k in kids[max(0, i - 3):i])
        def marker(k):
            s_ = lead(tables[k])
            if k > 0 and len([tr for tr in tables[k - 1].iter("TR") if cells(tr)]) <= 1 and "단위" in text(tables[k - 1]):
                s_ += " " + lead(tables[k - 1]) + " " + text(tables[k - 1])
            s_ = re.sub(r"\s", "", s_)
            m = re.findall(r"<(당기말?|전기말?)>", s_)
            return m[-1] if m else None
        nz = lambda x: re.sub(r"\s|&cr;", "", x)
        hdr = lambda t: tuple(nz(text(c)) for c in (cells(next((tr for tr in t.iter("TR") if cells(tr)), None)) or []))
        rows_ = lambda t: [tr for tr in t.iter("TR") if cells(tr)]
        mk = {k: marker(k) for k in range(len(tables))}
        n = 0
        for k, t in enumerate(tables):
            if not mk[k] or not mk[k].startswith("전기") or len(rows_(t)) < 2:
                continue
            want = "당기" + mk[k][2:]
            j = next((j for j in range(k - 1, max(-1, k - 5), -1) if mk[j] == want and hdr(tables[j]) == hdr(t) and len(rows_(tables[j])) == len(rows_(t))), None)
            if j is None and os.environ.get("SPC_ROLL_MARKER_ROWS", "1") != "0":

                j2 = next((j for j in range(k - 1, max(-1, k - 5), -1) if mk[j] == want and hdr(tables[j]) == hdr(t)), None)
                if j2 is not None:
                    tb_t, tb_j = list(t.iter("TBODY")), list(tables[j2].iter("TBODY"))
                    if len(tb_t) == len(tb_j) == 1 and len(rows_(tables[j2])) >= 2:
                        for ch in list(tb_t[0]):
                            tb_t[0].remove(ch)
                        for ch in tb_j[0]:
                            tb_t[0].append(copy.deepcopy(ch))
                        tb_t[0].text = tb_j[0].text
                        self.frozen.add(id(t))
                        n += 1
                        self.issues.append(f"[정리] 표{k} '<{mk[k]}>' 표 = 직전 보고서 '<{want}>' 표(표{j2}) 줄째 그대로(줄 수 달라 통째 바꿈) - 확인")
                continue
            if j is None:
                continue
            ok = True
            pairs = []
            for r1, r2 in zip(rows_(tables[j]), rows_(t)):
                c1, c2 = cells(r1), cells(r2)
                if len(c1) != len(c2):
                    ok = False
                    break
                pairs += [(x, y) for x, y in zip(c1[1:], c2[1:]) if parse_num(text(x)) is not None or text(x).strip() in ("-", "")]
            if not ok or not any(parse_num(text(x)) is not None for x, _ in pairs):
                continue
            for x, y in pairs:
                set_cell(y, text(x))
            self.frozen.add(id(t))
            n += 1
            self.issues.append(f"[정리] 표{k} '<{mk[k]}>' 표 = 직전 보고서 '<{want}>' 표(표{j}) 숫자 그대로 - 확인")

    def debt_holdings_zero(self, tables):
        ""
        if os.environ.get("SPC_DEBT_ZERO", "1") == "0":
            return
        wb = getattr(self.pool, "wb", None)
        if wb is None:
            return
        bs = [p for p in self.pool.pairs if p["sheet"] in ("BS", "B") and "채무증권" in re.sub(r"\s", "", str(p["label"]))]
        if not bs or any(p["cur"] for p in bs):
            return
        prevs = {abs(Decimal(str(p["prev"]))) for p in bs if p["prev"]}
        if not prevs:
            return
        eod = [m.group(1) for m in (re.match(r"^B\d*_(.+?)\s*EOD", sn) for sn in wb.sheetnames) if m]
        par = {c: p for p in self.root.iter() for c in p}
        def lead(t):
            p = par.get(t)
            if p is None:
                return ""
            kids = list(p)
            j = kids.index(t)
            return " ".join(text(k) for k in kids[max(0, j - 3):j])
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 3:
                continue
            ld = re.sub(r"\s", "", lead(t) + (" " + lead(tables[i - 1]) + text(tables[i - 1]) if i > 0 and len([r for r in tables[i - 1].iter("TR") if cells(r)]) <= 1 else ""))
            mk = re.findall(r"<(당기말?|전기말?)>", ld)
            if mk and mk[-1].startswith("전기"):
                continue
            hd = [re.sub(r"\s", "", text(c)) for c in cells(trs[0])]
            if not (hd and hd[0] == "종목" and any("장부" in h for h in hd) and any("액면" in h for h in hd)):
                continue
            bk = next(k for k, h in enumerate(hd) if "장부" in h)
            tot = next((tr for tr in trs if re.search(r"합\s*계", text(cells(tr)[0]))), None)
            if tot is None or len(cells(tot)) <= bk:
                continue
            tv = parse_num(text(cells(tot)[bk]))
            unit = table_unit(tables, i)
            if tv is None or not any(abs(tv * unit - pv) < unit for pv in prevs):
                continue
            keep, drop = [], []
            for tr in trs[1:]:
                if tr is tot:
                    continue
                lab = re.sub(r"\s|&cr;", "", text(cells(tr)[0]))
                (keep if any(e_ and e_ in lab for e_ in eod) else drop).append(tr)
            for tr in drop:
                pr = self._parent(t, tr)
                if pr is not None:
                    pr.remove(tr)
            sums = {}
            for tr in keep:
                cs = cells(tr)
                if len(cs) > bk:
                    set_cell(cs[bk], "-")
                for k, c in enumerate(cs[1:], 1):
                    if k != bk:
                        v = parse_num(text(c))
                        if v is not None and not re.search(r"\d{4}-\d{2}", text(c)):
                            sums[k] = sums.get(k, Decimal(0)) + v
            tcs = cells(tot)
            for k, c in enumerate(tcs[1:], 1):
                if k == bk:
                    set_cell(c, "-")
                elif parse_num(text(c)) is not None:
                    set_cell(c, fmt_num(sums.get(k, 0)))
            self.frozen.add(id(t))
            self.issues.append(f"[확인] 표{i} 채무증권 명세: A 당기말 잔액 0 - 상환·처분 {len(drop)}줄 지움, 기한이익상실(EOD) {len(keep)}줄 장부가액 '-'로 남김 - 확인")

    def share_pct_fix(self, tables):
        ""
        if os.environ.get("SPC_SHARE_PCT", "1") == "0":
            return
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 4:
                continue
            hdr_i = next((k for k, tr in enumerate(trs[:3]) if any(re.fullmatch(r"비\s*율", text(c).strip()) for c in cells(tr))), None)
            if hdr_i is None:
                continue
            hc = [re.sub(r"\s", "", text(c)) for c in cells(trs[hdr_i])]
            body = trs[hdr_i + 1:]
            tot = next((tr for tr in reversed(body) if re.search(r"합\s*계|총\s*계", text(cells(tr)[0]))), None)
            if tot is None:
                continue
            nb = len(cells(tot))
            off = nb - len(hc)
            pcols = [k + off for k, h in enumerate(hc) if h == "비율" and k + off - 1 >= 1]
            if not pcols:
                continue
            n = 0
            for pc in pcols:
                tv = parse_num(text(cells(tot)[pc - 1])) if pc - 1 < nb else None
                if not tv:
                    continue
                for tr in body:
                    cs = cells(tr)
                    if len(cs) != nb or text(cs[pc]).strip().endswith("%"):
                        continue
                    av = parse_num(text(cs[pc - 1]))
                    if av is None:
                        continue
                    new = "-" if av == 0 else f"{(abs(av) / abs(tv) * 100).quantize(Decimal('0.01'), rounding='ROUND_HALF_UP')}%"
                    if text(cs[pc]).strip() != new and set_cell(cs[pc], new):
                        n += 1
            if n:
                self.issues.append(f"[정리] 표{i} 비율 칸 {n}개 = 금액 ÷ 합계로 다시 씀 - 확인")

    def holdings_reorder(self, tables):
        ""
        if self.sibling or os.environ.get("SPC_HOLD_REORDER", "1") == "0":
            return
        _, broot = load_dsd(self.prior_path)
        nz = lambda x: re.sub(r"\s|&cr;", "", x)
        hdr = lambda t: tuple(nz(text(c)) for c in (cells(next((tr for tr in t.iter("TR") if cells(tr)), None)) or []))
        btabs = list(broot.iter("TABLE"))
        for i, t in enumerate(tables):
            g = grid(t)
            if not g or len(g) < 4:
                continue
            pcs = period_columns(g)
            if not pcs:
                continue
            (ca, cb), (pa, pb) = pcs
            body = [(tr, row) for tr, row in g[1:] if row and len(row) >= 4 and parse_num(text(row[0][0])) is None]
            labs = [nz(text(row[0][0])) for tr, row in body]
            dup = [l for l in set(labs) if l and labs.count(l) >= 2 and not re.search(r"합계|소계", l)]
            if len(dup) != 1:
                continue
            rows = [(tr, row) for (tr, row), l in zip(body, labs) if l == dup[0]]
            key2 = lambda row: nz(text(row[1][0])) if len(row) > 1 else ""
            if len({key2(r) for _, r in rows}) != len(rows):
                continue
            curv = lambda row: [c for c, a, b in row if a >= 2 and not (pa <= a <= pb) and parse_num(text(c)) is not None]
            bt = next((x for x in btabs if hdr(x) == hdr(t)), None)
            if bt is None:
                continue
            bg = grid(bt)
            bpcs = period_columns(bg)
            if not bpcs:
                continue
            (bca, bcb), (bpa, bpb) = bpcs
            bmap = {}
            for tr, row in bg[1:]:
                if len(row) > 1:
                    vals = [text(c) for c, a, b in row if a >= 2 and not (bpa <= a <= bpb) and parse_num(text(c)) is not None]
                    bmap[nz(text(row[1][0]))] = vals
            tuples = [[text(c) for c in curv(r)] for _, r in rows]
            if not tuples or any(len(x) < 3 for x in tuples) or any(key2(r) not in bmap for _, r in rows):
                continue
            k_ = len(tuples[0]) - 1
            assign, used = [], set()
            for _, r in rows:
                want = bmap[key2(r)][:k_]
                hit = [j for j, tp in enumerate(tuples) if tp[:k_] == want and j not in used]
                if len(hit) != 1:
                    assign = None
                    break
                used.add(hit[0])
                assign.append(hit[0])
            if not assign or assign == list(range(len(rows))):
                continue
            for (_, r), j in zip(rows, assign):
                for c, v in zip(curv(r), tuples[j]):
                    set_cell(c, v)
            self.issues.append(f"[셋팅] 표{i} 보유 명세: 당기 값을 거래처별로 다시 맞춤(같은 종류 이름 {len(rows)}줄 - 기준 보고서 보유수량·취득가액으로 짝) - 확인")

    def interim_add_prior_group(self, tables):
        ""
        if self.annual is None or self.sibling or os.environ.get("SPC_INT_ADD_PRIOR", "1") == "0":
            return
        AT = list(self.annual.iter("TABLE"))
        key = lambda t: [re.sub(r"\s", "", text(cells(tr)[0])) for tr in list(t.iter("TR"))[2:] if cells(tr)]
        for i, t in enumerate(tables):
            trs = list(t.iter("TR"))
            if len(trs) < 4:
                continue
            h0 = cells(trs[0])
            hc = [c for c in h0 if CUR.search(text(c))]
            if len(hc) != 1 or any(PRE.search(text(c)) for c in h0) or not re.search(r"당\s*(분|반)\s*기\s*말", text(hc[0])):
                continue
            k = int(hc[0].get("COLSPAN", "1") or 1)
            if k < 1 or h0[-1] is not hc[0]:
                continue
            kb = key(t)
            if len(kb) < 2:
                continue
            ga = next((x for x in AT if key(x) == kb and len(list(x.iter("TR"))) == len(trs)
                       and (lambda hh: hh and CUR.search(text(hh[-1])) and re.search(r"당\s*기\s*말", text(hh[-1])) and int(hh[-1].get("COLSPAN", "1") or 1) == k)(cells(list(x.iter("TR"))[0]))), None)
            if ga is None:
                continue
            gg = grid(ga)
            gs = next((a for c, a, b in gg[0][1] if c is cells(list(ga.iter("TR"))[0])[-1]), None)
            if gs is None or len(gg) != len(trs):
                continue
            ok = True
            plan = []
            for r, (tb, (tra, row)) in enumerate(zip(trs, gg)):
                if r == 0:
                    continue
                plan.append((tb, [copy.deepcopy(c) for c, a, b in row if a >= gs]))
            if not ok or any(v is None for _, v in plan):
                continue
            nh = copy.deepcopy(hc[0])
            set_cell(nh, re.sub(r"당\s*(분|반)\s*기\s*말", "전기말", text(hc[0])))
            trs[0].append(nh)
            for tb, new in plan:
                for c in new:
                    tb.append(c)
            self.issues.append(f"[반기] 표{i}: '전기말' 묶음({k}열)을 붙임 = 직전 연차 같은 표 당기말 값(BS 시점 비교, 책임자 확인) - 문장('전기말 현재 … 없습니다' 등) 확인")

    def prev_from_annual(self, tables):
        ""
        if not getattr(self, "prev_ann", None) or os.environ.get("SPC_PREV_FY_PIT", "1") == "0":
            return
        for i, t in enumerate(tables):
            ga = self.prev_ann.get(id(t))
            if ga is None:
                continue
            g = grid(t)
            pc, apc = period_columns(g), annual_pc(ga)[0]
            if not pc or not apc:
                continue
            (ca, cb), (pa, pb) = pc
            (aa, ab), _ = apc
            arow = {}
            for tr, row in ga:
                lab = norm_label(row_label(row, 1))
                v = [c for c, a, b in row[1:] if aa <= a <= ab]
                if len(v) == 1 and (lab or os.environ.get("SPC_PREV_ANN_NOLAB", "1") != "0"):
                    if lab:
                        arow.setdefault(lab, text(v[0]))
                    for c_, a_, b_ in (row if not lab else row[1:]):
                        t_ = norm_label(text(c_))
                        if t_ and parse_num(text(c_)) is None and not re.search(r"\d{4}-\d{2}", text(c_)):
                            arow.setdefault(t_, text(v[0]))
            n = 0
            for tr, row in g:
                lab = norm_label(row_label(row, 1))
                if not lab and os.environ.get("SPC_PREV_ANN_NOLAB", "1") != "0" and row and parse_num(text(row[0][0])) is None:
                    lab = norm_label(text(row[0][0]))
                ps = [c for c, a, b in row[1:] if pa <= a <= pb]
                if lab in arow and len(ps) == 1 and text(ps[0]) != arow[lab]:
                    if set_cell(ps[0], arow[lab]):
                        n += 1
            if n:
                self.issues.append(f"[셋팅] 표{i} 전기 열 {n}칸 = 직전 연차 같은 표 당기 값('전기' 비교 표 - BS 관련)")

    def bs_equity_sections(self, tables):
        ""
        if os.environ.get("SPC_BS_EQUITY", "1") == "0":
            return
        t = next((x for x in tables if self.kind.get(id(x)) == "BS"), None)
        if t is None:
            return
        g = grid(t)
        pcs = period_columns(g)
        if not pcs:
            return
        (ca, cb), (pa, pb) = pcs
        nk = lambda x: re.sub(r"^\s*([ⅠⅡⅢⅣⅤⅥⅦ]+|[IVX]+|\d+)\.|\s|\(주석[^)]*\)|\([^)]*\)", "", str(x))
        labs = [row_label(row, 1).strip() for tr, row in g]
        try:
            e0 = next(k for k, l in enumerate(labs) if re.sub(r"\s", "", l) == "자본")
            e1 = next(k for k, l in enumerate(labs) if re.sub(r"\s", "", l) == "자본총계")
        except StopIteration:
            return
        A = sorted([p for p in self.pool.pairs if p["sheet"] == "BS"], key=lambda p: p["row"])
        try:
            a0 = next(k for k, p in enumerate(A) if re.sub(r"\s", "", str(p["label"])) == "부채총계")
            a1 = next(k for k, p in enumerate(A) if re.sub(r"\s", "", str(p["label"])) == "자본총계")
        except StopIteration:
            return
        secs, cur = [], None
        for p in A[a0 + 1:a1]:
            if p.get("col") == 1 and re.match(r"^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦ]+|[IVX]+)\.", str(p["label"])):
                cur = [p, []]
                secs.append(cur)
            elif cur is not None and p.get("col", 0) == 0 and str(p["label"]).strip():
                cur[1].append(p)
        have = {nk(labs[k]) for k in range(e0 + 1, e1) if re.match(r"^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦ]+|[IVX]+)\.", labs[k])}
        have_all = {nk(l) for l in labs[e0 + 1:e1]}
        SYN = lambda x: "잉여금결손" if re.search(r"이익잉여금|결손금", x) else x
        raw_romans = " ".join(labs[k] for k in range(e0 + 1, e1))
        have |= {SYN(x) for x in have}
        miss = [(i, sh) for i, sh in enumerate(secs) if (sh[0]["cur"] or sh[0]["prev"]) and nk(sh[0]["label"]) not in have and nk(sh[0]["label"]) not in have_all
                and SYN(nk(sh[0]["label"])) not in have]
        if not miss:
            return

        unit0 = table_unit(tables, tables.index(t))
        sub = lambda tr: next((parse_num(text(c)) for c, a, b in grid_row(tr) if a == cb and parse_num(text(c)) is not None), None)
        tot = sub(g[e1][0])
        if tot is None:
            return
        ssum = Decimal(0)
        for k in range(e0 + 1, e1):
            if re.match(r"^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦ]+|[IVX]+)\.", labs[k]):
                v = sub(g[k][0]) or 0
                if "결손" in labs[k].split("(")[0] and v > 0:
                    v = -v
                ssum += v
        gap = Decimal(str(tot)) - ssum
        msum = sum(Decimal(str(self.pool.cur_of(sh[0], unit0))) for i, sh in miss)
        if abs(gap) < 1 or abs(gap - msum) >= 2:
            return
        unit = table_unit(tables, tables.index(t))
        head_tr = next((g[k][0] for k in range(e0 + 1, e1) if re.match(r"^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦ]+|[IVX]+)\.", labs[k])), None)
        item_tr = next((g[k][0] for k in range(e0 + 1, e1) if re.match(r"^\s*\d+\.", labs[k])), None)
        if head_tr is None or item_tr is None:
            return
        par = self._parent(t, head_tr)
        fmtv = lambda p, v: (fmt_num(self.pool.cur_of(dict(p, cur=v), unit)) if v else "-")
        romans = [g[k][0] for k in range(e0 + 1, e1) if re.match(r"^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦ]+|[IVX]+)\.", labs[k])]
        for i, (hp, kids) in miss:
            nxt = next((secs[j][0] for j in range(i + 1, len(secs))), None)
            before = next((tr for tr in romans if nxt is not None and nk(text(cells(tr)[0])) == nk(nxt["label"])), None)
            if before is None:
                before = g[e1][0]
            pos = list(par).index(before)
            new_rows = []
            h = copy.deepcopy(head_tr)
            for c, a, b in grid_row(h):
                if a == 0:
                    set_cell(c, "Ⅹ. " + re.sub(r'^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦ]+|[IVX]+)\.\s*', '', str(hp['label'])).strip())
                elif a == cb:
                    set_cell(c, fmtv(hp, hp["cur"]))
                elif a == pb:
                    set_cell(c, fmtv(hp, hp["prev"]))
                else:
                    set_cell(c, "")
            new_rows.append(h)
            for n, kp in enumerate(kids, 1):
                it = copy.deepcopy(item_tr)
                for c, a, b in grid_row(it):
                    if a == 0:
                        set_cell(c, f"{n}. " + re.sub(r'^\s*\d+\.\s*', '', str(kp['label'])).strip())
                    elif a == ca:
                        set_cell(c, fmtv(kp, kp["cur"]))
                    elif a == pa:
                        set_cell(c, fmtv(kp, kp["prev"]))
                    else:
                        set_cell(c, "")
                new_rows.append(it)
            for k, tr in enumerate(new_rows):
                par.insert(pos + k, tr)
            for tr in romans:
                c0 = cells(tr)[0]
                nm = re.sub(r"^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦ]+|[IVX]+)\.\s*", "", str(hp["label"])).strip()
                if f"({nm})" in text(c0):
                    set_cell(c0, text(c0).replace(f"({nm})", ""))
            self.issues.append(f"[추가] 재무상태표 자본에 A의 '{hp['label']}' 구역 넣음(이번 기 새 계정) - 주석 번호 확인")
        R = "ⅠⅡⅢⅣⅤⅥⅦ"
        g = grid(t)
        labs = [row_label(row, 1).strip() for tr, row in g]
        e0 = next(k for k, l in enumerate(labs) if re.sub(r"\s", "", l) == "자본")
        prev, shift = 0, 0
        for k in range(e0 + 1, len(g)):
            if re.sub(r"\s", "", labs[k]) == "자본총계":
                break
            m = re.match(r"^\s*([ⅠⅡⅢⅣⅤⅥⅦ]+|Ⅹ)\.", labs[k])
            if not m:
                continue
            c0 = g[k][1][0][0]
            if m.group(1) == "Ⅹ":
                shift += 1
                num = prev + 1
            else:
                num = (R.index(m.group(1)) + 1 if m.group(1) in R else prev + 1) + shift
            num = min(max(num, 1), len(R))
            set_cell(c0, re.sub(r"^\s*([ⅠⅡⅢⅣⅤⅥⅦ]+|Ⅹ)\.", R[num - 1] + ".", text(c0), count=1))
            prev = num

    def gana_renumber(self, tables):
        ""
        if os.environ.get("SPC_GANA_RENUMBER", "1") == "0":
            return
        seq = "가나다라마바사아자차카타파하"
        n_fix = 0
        for t in tables:
            block = []
            def flush():
                nonlocal n_fix
                got = [re.match(r"^\s*([가-하])\.", text(cells(x)[0])).group(1) for x in block]
                want = list(seq[:len(block)])
                if len(block) <= 14 and got != want:
                    for x, w in zip(block, want):
                        c0 = cells(x)[0]
                        set_cell(c0, re.sub(r"^(\s*)[가-하]\.", r"\g<1>" + w + ".", text(c0), count=1))
                    n_fix += 1
            for tr in t.iter("TR"):
                cs = cells(tr)
                l = text(cs[0]) if cs else ""
                if re.match(r"^\s*[가-하]\.", l):
                    block.append(tr)
                    continue
                if block:
                    flush()
                block = []
            if block:
                flush()
        if n_fix:
            self.issues.append(f"[이름] 끊긴 가·나·다 순번 {n_fix}곳 다시 매김")

    def roman_labels(self, tables):
        ""
        if os.environ.get("SPC_ROMAN_LABELS", "1") == "0":
            return
        R = {"I": "Ⅰ", "II": "Ⅱ", "III": "Ⅲ", "IV": "Ⅳ", "V": "Ⅴ", "VI": "Ⅵ", "VII": "Ⅶ", "VIII": "Ⅷ", "IX": "Ⅸ", "X": "Ⅹ"}
        labs = [(c, text(c)) for t in tables for tr in t.iter("TR") for c in cells(tr)[:1]]
        uni = sum(1 for _, l in labs if re.match(r"\s*[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.", l))
        lat = [(c, l) for c, l in labs if re.match(r"\s*(I{1,3}|IV|VI{0,3}|IX|X)\.\s", l)]
        if uni > len(lat) and lat:
            for c, l in lat:
                set_cell(c, re.sub(r"^(\s*)(I{1,3}|IV|VI{0,3}|IX|X)\.", lambda m: m.group(1) + R[m.group(2)] + ".", l, count=1))
            self.issues.append(f"[이름] 영문 로마 숫자 {len(lat)}줄을 보고서 꼴(Ⅰ.)로")
        head = " ".join(text(c) for t in tables[:40] for tr in list(t.iter("TR"))[:1] for c in cells(tr))
        p = "반기" if re.search(r"반\s*기", head) else "분기" if re.search(r"\d\s*분\s*기|당\s*분\s*기", head) else None
        hc = os.environ.get("SPC_HALF_CASH_LABEL", "auto")
        if p and (hc == "1" or (hc == "auto" and (self.sibling or self.annual is None) and not re.search(r"반\s*기|분\s*기|검토", os.path.basename(str(self.prior_path))) or (hc == "auto" and self.sibling))):
            for c, l in labs:
                if re.search(r"[ⅤⅥ]\.\s*기[초말]의\s*현금", l):
                    set_cell(c, re.sub(r"기([초말])의\s*현금", p + r"\1의 현금", l, count=1))

    def ratio_rows(self, tables):
        ""
        if os.environ.get("SPC_RATIO_ROWS", "1") == "0":
            return
        for t in tables:
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            idx = {}
            for tr in trs:
                m = re.match(r"\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+)\.", text(cells(tr)[0]))
                if m:
                    idx[m.group(1)] = tr
            for tr in trs:
                cs = cells(tr)
                m = re.search(r"\(\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+)\s*÷\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+)\s*\)", text(cs[0]))
                if not m or len(cs) < 3 or m.group(1) not in idx or m.group(2) not in idx or "%" not in text(cs[1]) + text(cs[2]):
                    continue
                a = [parse_num(text(c)) for c in cells(idx[m.group(1)])[1:3]]
                b = [parse_num(text(c)) for c in cells(idx[m.group(2)])[1:3]]
                if a[0] is None or b[0] is None:
                    continue
                old = text(cs[1]).strip()
                set_cell(cs[2], old)
                set_cell(cs[1], f"{Decimal(a[0]) / Decimal(b[0]) * 100:.2f}%" if b[0] > 0 else "N/A")
                self.issues.append(f"[셈] 비율 줄 '{text(cs[0]).strip()[:20]}' 다시 셈(전기 = 직전 당기)")

    def expand_single_period(self, tables):
        ""
        n = 0
        for t in tables:
            g = grid(t)
            if len(g) < 2 or self.kind.get(id(t)):
                continue
            hdr = " ".join(text(c) for tr, row in g[:2] for c, a, b in row)
            if re.search(r"기초|기말\s*잔액|증가|감소|특수관계|<\s*당|제\s*\d+\s*기", hdr) or PRE.search(hdr):
                continue
            curs = [(c, a, b) for c, a, b in g[0][1] if re.fullmatch(r"\s*당\s*기\s*(말)?\s*", text(c))]
            if len(curs) != 1:
                continue
            _, ca, cb = curs[0]
            if any(any(a < ca <= b or a <= cb < b for c, a, b in row if not (a == ca and b == cb)) for tr, row in g):
                continue
            vals = [parse_num(text(c)) for tr, row in g[1:] for c, a, b in row if ca <= a <= cb]
            if not any(v for v in vals if v is not None):
                continue
            for tr, row in g:
                mine = [c for c, a, b in row if ca <= a and b <= cb]
                if not mine:
                    continue
                last = mine[-1]
                pos = list(tr).index(last) + 1
                for k, c in enumerate(mine):
                    cp = copy.deepcopy(c)
                    if c is curs[0][0]:
                        set_cell(cp, re.sub(r"당", "전", text(c), count=1))
                    tr.insert(pos + k, cp)
            n += 1
        if n:
            self.issues.append(f"[비교] 직전에 당기만 있던 주석 표 {n}개에 전기 열을 붙임(값 = 직전 당기) - 표 확인")
        return n

    def fin_asset_net(self, tables):
        ""
        if os.environ.get("SPC_FIN_NET", "1") == "0":
            return
        for t in tables:
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 4 or "금융자산" not in re.sub(r"\s", "", text(cells(trs[0])[0])) or "공정가치" not in text(t):
                continue
            k = 2
            while k < len(trs):
                cs = cells(trs[k])
                labs = [re.sub(r"\s|&cr;", "", text(c)) for c in cs if parse_num(text(c)) is None and text(c).strip() not in ("", "-")]
                if labs and re.match(r"^(대손충당금|현재가치할인차금)", labs[-1]):
                    up = cells(trs[k - 1])
                    nu = [c for c in up if parse_num(text(c)) is not None or text(c).strip() == "-"]
                    nd = [c for c in cs if parse_num(text(c)) is not None or text(c).strip() == "-"]
                    if len(nu) == len(nd) and nu:
                        for cu, cd in zip(nu, nd):
                            a_, b_ = parse_num(text(cu)) or 0, parse_num(text(cd)) or 0
                            if b_:
                                set_cell(cu, fmt_num(a_ + b_) if a_ + b_ else "-")
                        par = self._parent(t, trs[k])
                        par.remove(trs[k])
                        trs.pop(k)
                        self.issues.append(f"[정리] 금융자산 범주 표: '{labs[-1]}' 줄을 위 자산 줄에 더해 순장부금액으로")
                        continue
                k += 1

    def fund_per_unit(self, tables):
        ""
        if os.environ.get("SPC_FUND_PER_UNIT", "1") == "0":
            return
        KIND = (("np", re.compile(r"좌당\s*(당기)?\s*순(이익|손익|손실)")), ("nav", re.compile(r"기준\s*가격.*좌당|좌당.*기준\s*가격")))
        def src(kind):
            rx = dict(KIND)[kind]
            for p in self.pool.pairs:
                v = p.get("cur")
                if v is None or not rx.search(re.sub(r"\s+", " ", str(p["label"]))):
                    continue
                try:
                    v = Decimal(str(v))
                except Exception:
                    continue
                if v != v.to_integral_value() or abs(v) < 100000:
                    return v
            return None
        n = 0
        for t in tables:
            g = grid(t)
            pcs = period_columns(g)
            if not pcs or len(pcs) < 2:
                continue
            (ca, cb), (pa, pb) = pcs[0], pcs[1]
            for tr, row in g:
                lab = row_label(row, 1)
                kind = next((k for k, rx in KIND if rx.search(lab)), None)
                if not kind:
                    continue
                pv = [(c, a) for c, a, b in row[1:] if pa <= a <= pb and text(c).strip()]
                if not pv:
                    continue
                off = pv[0][1] - pa
                cc = next((c for c, a, b in row[1:] if a == ca + off), None)
                if cc is None or text(cc).strip():
                    continue
                v = src(kind)
                if v is None:
                    try:
                        pvd = Decimal(text(pv[0][0]).strip().strip("()").replace(",", "")) * (-1 if "(" in text(pv[0][0]) else 1)
                    except Exception:
                        pvd = None
                    if pvd is not None:
                        hits = [p for p in self.pool.pairs if p.get("prev") is not None and p.get("cur") is not None
                                and Decimal(str(p["prev"])) != Decimal(str(p["prev"])).to_integral_value()
                                and Decimal(str(p["prev"])).quantize(Decimal("0.01"), rounding="ROUND_HALF_UP") == pvd]
                        if len({Decimal(str(p["cur"])) for p in hits}) == 1:
                            v = Decimal(str(hits[0]["cur"]))
                if v is None:
                    continue
                q = v.quantize(Decimal("0.01"), rounding="ROUND_HALF_UP")
                set_cell(cc, f"({abs(q):,.2f})" if q < 0 else f"{q:,.2f}")
                n += 1
        if n:
            self.issues.append(f"[채움] 투자신탁 1,000좌당 순이익·기준가격 {n}칸: 조서 값(소수 둘째 자리)")

    def fund_unit_text(self, tables):
        ""
        if os.environ.get("SPC_FUND_UNIT", "1") == "0":
            return
        t = next((x for x in tables if re.search(r"발행좌수\s*당기", text(x))), None)
        if t is None:
            return
        rows = {re.sub(r"\s", "", text(cells(tr)[0])): tr for tr in t.iter("TR") if cells(tr)}
        def val(pat):
            for k, tr in rows.items():
                if re.match(pat, k):
                    v = [parse_num(text(c)) for c in cells(tr)[1:] if parse_num(text(c)) is not None]
                    return v[0] if v else None
        units, equity = val(r"^(I\.|Ⅰ\.)?원본"), val(r"^자본총계")
        if not units or not equity:
            return
        get = lambda pat: next((tr for k, tr in rows.items() if re.search(pat, k)), None)
        cu, pu, cp, pp = get(r"발행좌수당기"), get(r"발행좌수전기"), get(r"기준가격당기"), get(r"기준가격전기")
        old_cu = re.search(r":\s*([\d,]+)", text(cells(cu)[0])) if cu is not None else None
        old_cp = re.search(r":\s*([\d,.]+)", text(cells(cp)[0])) if cp is not None else None
        if pu is not None and old_cu:
            set_cell(cells(pu)[0], re.sub(r":\s*[\d,]+", f": {old_cu.group(1)}", text(cells(pu)[0]), count=1))
        if pp is not None and old_cp:
            set_cell(cells(pp)[0], re.sub(r":\s*[\d,.]+", f": {old_cp.group(1)}", text(cells(pp)[0]), count=1))
        if cu is not None:
            set_cell(cells(cu)[0], re.sub(r":\s*[\d,]+", f": {fmt_num(units)}", text(cells(cu)[0]), count=1))
        if cp is not None:
            price = (Decimal(equity) / Decimal(units) * 1000).quantize(Decimal("0.01"), rounding="ROUND_HALF_UP")
            set_cell(cells(cp)[0], re.sub(r":\s*[\d,.]+", f": {price:,.2f}", text(cells(cp)[0]), count=1))
        self.issues.append("[문구] 발행좌수·천좌당 기준가격 문구를 원본·자본총계로 다시 셈(전기 = 직전 보고서 당기)")

    def is_missing_rows(self, tables):
        ""
        self._missing_rows(tables, "IS")
        if "_WP" in self.pool.wb.sheetnames and os.environ.get("SPC_BS_ADD_WP", "1") != "0":
            self._missing_rows(tables, "BS")
        if "_WP" in self.pool.wb.sheetnames and os.environ.get("SPC_CF_ADD_WP", "1") != "0":
            self._missing_rows(tables, "CF")

    def _missing_rows(self, tables, sheet):
        if self.sibling or os.environ.get("SPC_IS_ADD", "1") == "0":
            return
        k_ = lambda x: re.sub(r"^\s*(\(\d+\)|\d+\.|[ⅠⅡⅢⅣⅤⅥⅦⅧ]+\.|[IV]+\.)\s*|\(주석[^)]*\)|\s", "", str(x))
        cf = sheet == "CF"
        if cf:
            k_ = lambda x: re.sub(r"^\s*(\(\d+\)|\d+\.|[가-힣]\.|[ⅠⅡⅢⅣⅤⅥⅦⅧ]+\.|[IV]+\.)\s*|\(주석[^)]*\)|\s", "", str(x))
        SEC, ITEM = (r"^\s*\d+\.", r"^\s*[가-힣]\.") if cf else (r"^\s*\(\d+\)", r"^\s*\d+\.")
        P = sorted((p for p in self.pool.pairs if p["sheet"] == sheet and p.get("col", 0) == 0), key=lambda p: p["row"])
        if sheet == "IS" and os.environ.get("SPC_IS_ADD_HDR", "1") != "0":
            r0 = {p["row"] for p in P}
            hd = {}
            for p in self.pool.pairs:
                if p["sheet"] == sheet and p["row"] not in r0 and (p["row"] not in hd or p.get("col", 0) < hd[p["row"]].get("col", 0)):
                    hd[p["row"]] = p
            HDR_ = [dict(p, cur=None, prev=None) for p in hd.values()]
        else:
            HDR_ = []
        t = next((x for x in tables if self.kind.get(id(x)) == sheet), None)
        guessed = t is None
        if t is None and sheet == "IS":
            names = {k_(p["label"]) for p in P}
            sc = [(sum(1 for tr in x.iter("TR") if cells(tr) and k_(text(cells(tr)[0])) in names), x) for x in tables]
            sc = [z for z in sc if z[0] >= 3]
            t = max(sc, key=lambda z: z[0])[1] if sc else None
        if t is None and cf:
            pv_ = {(abs(Decimal(str(p["cur"] or 0))), abs(Decimal(str(p["prev"] or 0)))) for p in self.pool.pairs if p["sheet"] == "CF" and (p["cur"] or p["prev"])}
            def sc_(x):
                n_ = 0
                for tr in x.iter("TR"):
                    vs = [abs(parse_num(text(c)) or 0) for c in cells(tr)[1:] if text(c).strip()]
                    if len(vs) >= 2 and (vs[0], vs[-1]) in pv_:
                        n_ += 1
                return n_
            sc = [z for z in ((sc_(x), x) for x in tables) if z[0] >= 5]
            t = max(sc, key=lambda z: z[0])[1] if sc else None
        g = grid(t) if t is not None else None
        if not g or not period_columns(g):
            return
        i = tables.index(t)
        unit = table_unit(tables, i)
        trs = [tr for tr in t.iter("TR") if cells(tr)]
        have = {}
        for tr in trs:
            have.setdefault(k_(text(cells(tr)[0])), tr)
        sec_tpl = next((tr for tr in trs if re.match(SEC, text(cells(tr)[0]))), None)
        item_tpl = next((tr for tr in trs if re.match(ITEM, text(cells(tr)[0]))), None)
        if item_tpl is None:
            return
        rows_in = [p["row"] for p in P if k_(p["label"]) in have]
        if cf:
            vv_ = set()
            for tr in trs:
                vs = [abs(parse_num(text(c)) or 0) for c in cells(tr)[1:] if text(c).strip()]
                if len(vs) >= 2:
                    vv_.add((vs[0], vs[-1]))
            q1 = lambda v: (abs(Decimal(str(v or 0))) / unit).quantize(Decimal(1))
            rows_in += [p["row"] for p in P if (p["cur"] or p["prev"]) and (q1(p["cur"]), q1(p["prev"])) in vv_]
        if len(rows_in) < 3:
            return
        lo, hi = min(rows_in), max(rows_in)
        P = [p for p in P if lo <= p["row"] <= hi]
        if HDR_:
            P = sorted(P + [h for h in HDR_ if lo <= h["row"] <= hi], key=lambda p: p["row"])
        existing = {}
        for tr in trs:
            vs = [abs(parse_num(text(c)) or 0) for c in cells(tr)[1:] if text(c).strip()]
            if len(vs) >= 2:
                existing.setdefault((vs[0], vs[-1]), tr)
        last, added, seen = None, [], set()
        def adv(tr):
            if sheet != "BS" or os.environ.get("SPC_BS_ADD_END", "1") == "0" or not cells(tr) or not re.match(r"^\s*\d+\.", text(cells(tr)[0])):
                return tr
            par_ = self._parent(t, tr)
            kids = list(par_)
            j = kids.index(tr)
            while j + 1 < len(kids) and cells(kids[j + 1]) and re.match(r"^\s*\d+\.", text(cells(kids[j + 1])[0])):
                j += 1
            return kids[j]
        if cf:
            P = sorted((p for p in self.pool.pairs if p["sheet"] == "CF" and lo <= p["row"]), key=lambda p: p["row"])
        for p in P:
            if re.match(r"^\s*([ⅠⅡⅢⅣⅤⅥⅦⅧ]+|[IV]+)\.", str(p["label"])) or (cf and re.match(SEC, str(p["label"]))):
                if k_(p["label"]) in have:
                    last = have[k_(p["label"])]
                    if cf and p["cur"] and os.environ.get("SPC_CF_SUB_FILL", "1") != "0":
                        fl_ = [c for c in cells(last)[1:] if text(c).strip()]
                        if len(fl_) >= 2 and text(fl_[0]).strip() == "-":
                            set_cell(fl_[0], fmt_num((Decimal(str(p["cur"])) / unit).quantize(Decimal(1))))
                continue
            key = k_(p["label"])
            if not key:
                continue
            if key in have and key not in seen:
                last = adv(have[key])
                seen.add(key)
                continue
            sk = re.sub(r"증가\(감소\)|감소\(증가\)", lambda m: "감소(증가)" if m.group(0).startswith("증") else "증가(감소)", key)
            if cf and sk != key and sk in have and sk not in seen and os.environ.get("SPC_CF_DIR_SWAP", "1") != "0":

                tr_ = have[sk]
                c0 = cells(tr_)[0]
                old = text(c0)
                new = re.sub(r"증가\s*\(\s*감소\s*\)|감소\s*\(\s*증가\s*\)", lambda m: "감소(증가)" if m.group(0).startswith("증") else "증가(감소)", old)
                if new != old and set_cell(c0, new):
                    self.issues.append(f"[정리] 현금흐름표 '{old.strip()[:24]}' → '{new.strip()[:24]}'(조서 증감 방향 표기) - 확인")
                last = adv(tr_)
                seen.update({key, sk})
                continue
            if not (p["cur"] or p["prev"]) or key in seen:
                continue
            if (sheet in ("IS", "CF") and self.annual is not None and not p["cur"]
                    and os.environ.get("SPC_INT_ADD_CUR_ONLY", "1") != "0"):

                continue
            q0 = lambda v: (abs(Decimal(str(v or 0))) / unit).quantize(Decimal(1))
            if (q0(p["cur"]), q0(p["prev"])) in existing:
                if os.environ.get("SPC_ADD_ANCHOR", "1") != "0":
                    last = adv(existing[(q0(p["cur"]), q0(p["prev"]))])
                    seen.add(key)
                continue
            if last is None:
                continue
            is_sec = bool(re.match(SEC, str(p["label"])))
            tpl = sec_tpl if is_sec and sec_tpl is not None else item_tpl
            nt = copy.deepcopy(tpl)
            cs = cells(nt)
            set_cell(cs[0], str(p["label"]).strip() if is_sec else ("가. " + re.sub(r"^\s*[가-힣]\.\s*|^[가나다라마바사아자차카타파하]\s+(?=\S)", "", str(p["label"]).strip()) if cf
                                                                    else "1. " + re.sub(r"^\s*\d+\.\s*", "", str(p["label"]).strip())))
            nums = [c for c in cs[1:] if parse_num(text(c)) is not None or text(c).strip() in ("", "-")]
            filled = [c for c in cs[1:] if text(c).strip()]
            q = lambda v: fmt_num(((abs(Decimal(str(v or 0))) if sheet == "IS" else Decimal(str(v or 0))) / unit).quantize(Decimal(1))) if v else "-"
            if len(filled) >= 2:
                set_cell(filled[0], q(p["cur"]))
                if os.environ.get("SPC_ADD_CLEAR_MID", "1") != "0":
                    for c_ in filled[1:-1]:
                        set_cell(c_, "-")
                wp_int = self.annual is not None and "_WP" in self.pool.wb.sheetnames and sheet in ("IS", "CF") \
                    and os.environ.get("SPC_WP_INT_PREV", "1") != "0"
                set_cell(filled[-1], "" if wp_int else q(p["prev"]))
                if wp_int:
                    self.issues.append(f"[확인] {sheet} 새 줄 '{str(p['label']).strip()[:30]}' 전기(전년 같은 기간) 값: 조서에 없음(조서 전기 열은 연간) - 전년 같은 기간 보고서에서 입력")
            par = self._parent(t, last)
            pos_ = list(par).index(last) + 1
            if sheet == "BS" and not is_sec and os.environ.get("SPC_BS_ADD_END", "1") != "0":
                kids = list(par)
                while pos_ < len(kids) and cells(kids[pos_]) and re.match(r"^\s*\d+\.", text(cells(kids[pos_])[0])):
                    pos_ += 1
            par.insert(pos_, nt)
            last = nt
            seen.add(key)
            added.append(str(p["label"]).strip())
        if len(added) > (4 if guessed or sheet == "IS" or os.environ.get("SPC_ADD_MANY_WP", "1") == "0" else 10):
            for tr in [tr for tr in t.iter("TR") if cells(tr) and re.sub(r"^\s*\d+\.\s*", "", text(cells(tr)[0])) in added]:
                pr = self._parent(t, tr)
                if pr is not None:
                    pr.remove(tr)
            self.issues.append(f"[확인] {'손익계산서' if sheet == 'IS' else '재무상태표'} 빠진 줄 후보가 {len(added)}개라 넣지 않음")
            return
        if added and cf:
            KO = "가나다라마바사아자차카타파하"
            n = 0
            for tr in [tr for tr in t.iter("TR") if cells(tr)]:
                lab = text(cells(tr)[0])
                if re.match(r"^\s*(\d+\.|[ⅠⅡⅢⅣⅤⅥⅦⅧ]+\.|[IV]+\.)", lab):
                    n = 0
                elif re.match(ITEM, lab) and n < len(KO):
                    set_cell(cells(tr)[0], re.sub(r"^\s*[가-힣]\.", f"{KO[n]}.", lab, count=1))
                    n += 1
            self.issues.append(f"[검산] 현금흐름표에 조서엔 있고 보고서엔 없던 줄을 더함: {', '.join(added)}")
        elif added:
            n = 0
            for tr in [tr for tr in t.iter("TR") if cells(tr)]:
                lab = text(cells(tr)[0])
                if re.match(r"^\s*(\(\d+\)|[ⅠⅡⅢⅣⅤⅥⅦⅧ]+\.|[IV]+\.)", lab):
                    n = 0
                elif re.match(r"^\s*\d+\.", lab):
                    n += 1
                    set_cell(cells(tr)[0], re.sub(r"^\s*\d+\.", f"{n}.", lab, count=1))
            self.issues.append(f"[검산] {'손익계산서' if sheet == 'IS' else '재무상태표'}에 A엔 있고 보고서엔 없던 줄을 더함: {', '.join(added)}")

    def cf_missing_items(self, tables):
        ""
        if os.environ.get("SPC_CF_ADD", "1") == "0":
            return
        t = next((x for x in tables if self.kind.get(id(x)) == "CF"), None) or \
            next((x for x in tables if len(re.findall(r"현금유출액", text(x))) >= 2 and re.search(r"기말의\s*현금", text(x))), None)
        g = grid(t) if t is not None else None
        if not g or not period_columns(g):
            return
        (ca, cb), (pa, pb) = period_columns(g)
        def cfk(x):
            k = re.sub(r"\s", "", re.sub(r"^\s*(\d+|[가-하])\.\s*|\(주석[^)]*\)", "", str(x)))
            k = re.sub(r"유동화대출채권의?(취득|양수)", "유동화대출채권의양수", k)
            k = re.sub(r"유동화(대출채권|자산)이자수익", "유동화자산이자수익", k)
            return norm_label(re.sub(r"의(발행|이자비용)", r"\1", k))
        k_ = lambda x: re.sub(r"^\s*(\d+|[가-하]|[ⅠⅡⅢⅣⅤ]+)\.|\s|\(주석[^)]*\)", "", str(x))
        P = sorted((p for p in self.pool.pairs if p["sheet"] == "CF" and p.get("col", 0) == 0), key=lambda p: p["row"])
        secs, cur = {}, None
        for p in P:
            l = k_(p["label"])
            if re.search(r"(유입|유출)액$", l):
                cur = l
                secs[cur] = []
            elif cur and re.match(r"^\s*[가-하]\.", str(p["label"])):
                secs[cur].append(p)
        trs = list(t.iter("TR"))
        lab = lambda tr: text(cells(tr)[0]) if cells(tr) else ""
        added = []
        for i, tr in enumerate(trs):
            h = k_(lab(tr))
            if h not in secs:
                continue
            cs = cells(tr)
            hv = next((parse_num(text(c)) for c in cs[1:] if parse_num(text(c)) is not None), None)
            kids = []
            for tr2 in trs[i + 1:]:
                if not re.match(r"^\s*[가-하]\.", lab(tr2)):
                    break
                kids.append(tr2)
            first = lambda tr2: next((parse_num(text(c)) for c in cells(tr2)[1:] if parse_num(text(c)) is not None), None)
            ksum = sum(abs(first(x) or 0) for x in kids)
            any_kid = next((x for x in trs if re.match(r"^\s*[가-하]\.", lab(x))), None)
            if hv is None or abs(abs(hv) - ksum) < 1 or (not kids and any_kid is None):
                continue
            have = {k_(lab(x)) for x in kids}
            miss = [p for p in secs[h] if (p["cur"] or 0) and k_(p["label"]) not in have and
                    not any(sim(k_(p["label"]), hh) >= 0.85 for hh in have)]
            if not miss or abs(ksum + sum(abs(p["cur"]) for p in miss) - abs(hv)) >= 1:
                continue
            par = self._parent(t, kids[-1] if kids else tr)
            zero = [x for x in kids if all((parse_num(text(c)) or 0) == 0 for c in cells(x)[1:])]
            if zero and os.environ.get("SPC_CF_ADD_PRIOR_NAME", "1") != "0":
                unit_ = table_unit(tables, tables.index(t))
                for p in list(miss):
                    z = next((x for x in zero if cfk(lab(x)) == cfk(p["label"])), None)
                    if z is None:
                        continue
                    for c, a, b in grid_row(z):
                        if c is cells(z)[0] or c.tag == "TH":
                            continue
                        if ca <= a <= cb and parse_num(text(c)) is not None:
                            set_cell(c, fmt_num(abs(self.pool.cur_of(p, unit_))))
                        elif pa <= a <= pb and parse_num(text(c)) is not None and p["prev"]:
                            set_cell(c, fmt_num(abs(p["prev"])))
                    zero.remove(z)
                    miss.remove(p)
                    added.append(f"{str(p['label']).strip()}→직전 이름 '{lab(z)}'")
            keep = [x for x in kids if x not in zero]
            tmpl = kids[-1] if kids else any_kid
            for x in zero:
                par.remove(x)
            kids = keep
            pos = (list(par).index(kids[-1]) if kids else list(par).index(tr))
            for n, p in enumerate(miss):
                nt = copy.deepcopy(tmpl)
                ncs = cells(nt)
                pre = HANGUL_SEQ[(len(kids) + n) % len(HANGUL_SEQ)] if "HANGUL_SEQ" in globals() else "가나다라마바사아자차카타파하"[(len(kids) + n) % 14]
                nm = re.sub(r'^\s*[가-하]\.\s*', '', str(p['label'])).strip()
                if os.environ.get("SPC_GANA_SPACE", "1") != "0":
                    nm = re.sub(r"^[가나다라마바사아자차카타파하]\s+(?=\S)", "", nm)
                if os.environ.get("SPC_CF_ADD_PRIOR_NAME", "1") != "0":
                    gz = next((x for x in getattr(self, "_gone", {}).get(id(t), []) if cfk(x) == cfk(nm)), None)
                    if gz:
                        nm = re.sub(r'^\s*[가-하]\.\s*', '', gz).strip()
                set_cell(ncs[0], f"{pre}. " + nm)
                gr = grid_row(nt)
                for c, a, b in gr:
                    if c is ncs[0] or c.tag == "TH":
                        continue
                    if ca <= a <= cb and parse_num(text(c)) is not None:
                        set_cell(c, fmt_num(abs(self.pool.cur_of(p, table_unit(tables, tables.index(t))))))
                    elif pa <= a <= pb and parse_num(text(c)) is not None:
                        set_cell(c, fmt_num(abs(p["prev"] or 0)) if p["prev"] else "-")
                par.insert(pos + 1 + n, nt)
                added.append(str(p["label"]).strip())
            for n, x in enumerate(kids + [None] * 0):
                pass
            seq = "가나다라마바사아자차카타파하"
            allk = []
            for x in list(par)[list(par).index(tr) + 1:]:
                if x.tag != "TR" or not re.match(r"^\s*[가-하]\.", lab(x)):
                    break
                allk.append(x)
            for n, x in enumerate(allk):
                c0 = cells(x)[0]
                set_cell(c0, re.sub(r"^\s*[가-하]\.", f"{seq[n % 14]}.", text(c0), count=1))
        if added:
            self.issues.append(f"[검산] 현금흐름표 소계가 항목 합과 달라 A에서 빠진 줄을 더함: {', '.join(added)}")

    def interim_relabel(self, tables):
        ""
        if self.annual is None or os.environ.get("SPC_INTERIM_RELABEL", "1") == "0":
            return
        strip = lambda x: re.sub(r"^\s*((\d+|[가-하])\.|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.)\s*|\(주석[^)]*\)|\s|&cr;", "", x)
        pre = lambda x: (re.match(r"^\s*((\d+|[가-하])\.|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.)", x) or [None, ""])[1] if True else ""
        kind = lambda p_: "가" if re.match(r"[가-하]", p_ or "") else "1" if re.match(r"\d", p_ or "") else "Ⅰ" if p_ else ""
        n = 0
        for t in tables:
            ga = self.amap.get(id(t))
            g = grid(t)
            if not ga or not g or id(t) in self.frozen:
                continue
            def secs(gr):
                out, sec = [], ""
                for tr, row in gr[1:]:
                    lab = row_label(row, 1).strip()
                    p_ = pre(lab)
                    if kind(p_) in ("Ⅰ", "1") and not re.match(r"^\s*[가-하]\.", lab):
                        sec = strip(lab) if kind(p_) == "1" else sec
                        if kind(p_) == "Ⅰ":
                            sec = strip(lab)
                    out.append((lab, p_, sec, row))
                return out
            A_ = secs(ga)
            used = set()
            for lab, p_, sec, row in secs(g):
                if kind(p_) != "가" or not strip(lab):
                    continue
                cand = [(sim(strip(lab), strip(l2)), k, l2) for k, (l2, p2, s2, r2) in enumerate(A_)
                        if k not in used and kind(p2) == "가" and (s2 == sec or sim(s2, sec) >= 0.8)]
                if not cand:
                    continue
                sc, k, l2 = max(cand)
                if strip(l2) == strip(lab):
                    used.add(k)
                    continue
                vals = [parse_num(text(c)) for c, a, b in row[1:]]
                if sc < 0.45:
                    continue
                used.add(k)
                new = re.sub(r"^\s*[가-하]\.\s*", "", l2).strip()
                c0 = row[0][0]
                if set_cell(c0, f"{p_} {new}"):
                    n += 1
        if n:
            self.issues.append(f"[반기] 항목 이름 {n}곳을 직전 연차 보고서 이름으로 바꿈")

    HEAD_RX = re.compile(r"(^|&cr;)(\s*)(\d{1,2})(\.\s*)([가-힣])")

    def _note_heads(self, root):
        ""
        out = []
        for e in root.iter("P"):
            t = "".join(e.itertext())
            m = re.search(r"(?:^|&cr;)\s*(\d{1,2})\.\s*([가-힣][^&]{0,30})\s*(&cr;)*\s*$", t)
            if m and len(m.group(2)) <= 30:
                out.append((e, int(m.group(1)), m.group(2).strip()))
        return out

    def _fill_borrowed(self, els):
        ""
        miss = []
        first = self.pool.info.get("당기 기수") == 1
        def find(lab):
            k = re.sub(r"^\s*([ⅠⅡⅢⅣⅤⅥⅦⅧ]+|\d+)\.\s*|\(주\d*\)|\s", "", lab)
            if re.search(r"좌\s*당", k):
                return next((p for p in self.pool.pairs if re.search(r"좌\s*당", str(p["label"])) and re.search(r"순(이익|손익|손실)", str(p["label"]))), None), "unit"
            if re.search(r"^당기순(이익|손익|손실)", k):
                return next((p for p in self.pool.pairs if p["sheet"] == "IS" and re.search(r"당기순(이익|손익|손실)", str(p["label"]))
                             and not re.search(r"좌당|대비|과세", str(p["label"]))), None), "won"
            return next((p for p in self.pool.pairs if norm_label(p["label"]) == norm_label(lab)), None), "won"
        for x in els:
            for t in x.iter("TABLE"):
                g = grid(t)
                pcs = period_columns(g) if g else None
                for tr, row in (g or [])[1:]:
                    lab = row_label(row, 1)
                    nums = [c for c, a, b in row[1:]]
                    if not lab or not nums:
                        continue
                    p, kind = find(lab)
                    if p is None:
                        miss.append(lab.strip()[:20])
                        continue
                    def fm(v):
                        if v is None:
                            return ""
                        v = Decimal(str(v))
                        if kind == "unit":
                            q = abs(v).quantize(Decimal("0.01"), rounding="ROUND_HALF_UP")
                            return f"({q})" if v < 0 else f"{q}"
                        return fmt_num(v.quantize(Decimal(1), rounding="ROUND_HALF_UP"))
                    set_cell(nums[0], fm(p.get("cur")))
                    if len(nums) > 1:
                        set_cell(nums[-1], "" if first else fm(p.get("prev")))
        return miss

    def sibling_cf_tail(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_CF_TAIL", "1") == "0":
            return
        t = next((x for x in tables if self.kind.get(id(x)) == "CF"), None)
        if t is None:
            return
        ROM = "ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ"
        trs = [tr for tr in t.iter("TR") if cells(tr)]
        lab = lambda tr: text(cells(tr)[0])
        nz = lambda x: re.sub(r"\s", "", x)
        fx = next((tr for tr in trs if re.search(r"외화현금의\s*환산", lab(tr))), None)
        if fx is not None and all(text(c).strip() in ("", "-") for c in cells(fx)[1:]):
            par = self._parent(t, fx)
            k = trs.index(fx)
            m = re.match(r"^\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ])\.", lab(fx))
            if par is not None and m:
                par.remove(fx)
                for tr in trs[k + 1:]:
                    m2 = re.match(r"^(\s*)([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ])\.", lab(tr))
                    if m2 and ROM.index(m2.group(2)) > 0:
                        new = lab(tr).replace(m2.group(2) + ".", ROM[ROM.index(m2.group(2)) - 1] + ".", 1)
                        new = new.replace("(Ⅰ+Ⅱ+Ⅲ)", "(Ⅰ+Ⅱ)")
                        set_cell(cells(tr)[0], new)
                trs = [tr for tr in t.iter("TR") if cells(tr)]
                self.issues.append("[셋팅] 첫 보고서 현금흐름표: 값 없는 '외화현금의 환산차익' 줄 뺌, 뒤 번호 당김")
        self._cf_tail_t = t

    def cf_activity_names(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_CF_ACT_NAME", "1") == "0":
            return
        t = next((x for x in tables if self.kind.get(id(x)) == "CF"), None)
        if t is None:
            return
        sec = None
        n = 0
        for tr in t.iter("TR"):
            cs = cells(tr)
            if not cs:
                continue
            l = text(cs[0])
            m = re.match(r"^\s*[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]\.\s*(\S+?활동)", l)
            if m:
                sec = m.group(1)
                continue
            m2 = re.match(r"^(\s*\d+\.\s*)(\S+?활동)(.*현금(유입|유출)액.*)$", l)
            if m2 and sec and m2.group(2) != sec:
                tail = m2.group(3)
                if re.match(r"^으로\s*인한\s*", tail) and not re.search(r"으로", sec):
                    tail = re.sub(r"^으로\s*인한\s*", " ", tail)
                set_cell(cs[0], m2.group(1) + sec + tail)
                n += 1
        if n:
            self.issues.append(f"[이름] 현금흐름표 소계 줄 {n}개 활동 이름을 구역 이름으로 맞춤")

    def fee_table_residual(self, tables):
        ""
        if os.environ.get("SPC_FEE_RESID", "1") == "0":
            return
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;", "", x)
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 5 or "보수미지급금" not in [nz(text(c)) for c in cells(trs[1])]:
                continue
            body = [cells(tr) for tr in trs[2:]]
            tot = next((cs for cs in body if nz(text(cs[0])) in ("합계", "계")), None)
            det = [cs for cs in body if cs is not tot]
            if tot is None or not det:
                continue
            nv = len(tot) - 1
            for k in range(nv):
                tc = tot[1 + k]
                tv = parse_num(text(tc))
                if tv is None:
                    continue
                cols = [cs[len(cs) - nv + k] for cs in det if len(cs) >= nv + 1]
                if len(cols) != len(det):
                    continue
                blank = [c for c in cols if text(c).strip() in ("", "-")]
                vals = [parse_num(text(c)) for c in cols if c not in blank]
                if len(blank) != 1 or any(v is None for v in vals):
                    continue
                r_ = tv - sum(vals)
                if r_ > 0:
                    set_cell(blank[0], fmt_num(r_))
                    self.issues.append(f"[확인] 표{i} 보수 표 빈 칸 = 합계 − 나머지 {fmt_num(r_)}(A에 줄 없음)")

    def holdings_qty_fill(self, tables):
        ""
        if os.environ.get("SPC_HOLD_QTY", "1") == "0" or "주석" not in self.pool.wb.sheetnames:
            return
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;|㈜|\(주\)|주식회사", "", str(x)) if x is not None else ""
        ws = self.pool.wb["주석"]
        qty = {}
        for row in ws.iter_rows(max_row=min(ws.max_row or 400, 400), max_col=min(ws.max_column or 20, 20), values_only=True):
            for k, v in enumerate(row[:-1]):
                if isinstance(v, str) and len(nz(v)) >= 4 and nz(v) not in qty:
                    nv = row[k + 1]
                    if isinstance(nv, (int, float)) and not isinstance(nv, bool) and nv > 0 and float(nv).is_integer():
                        qty[nz(v)] = int(nv)
        if not qty:
            return
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 4:
                continue
            h = [nz(text(c)) for c in cells(trs[0])]
            if "보유수량" not in h:
                continue
            qi = h.index("보유수량")
            plan, tot = [], None
            for tr in trs[2:]:
                cs = cells(tr)
                labs = [nz(text(c)) for c in cs if parse_num(text(c)) is None and text(c).strip() not in ("", "-") and not text(c).strip().endswith("%")]
                if not labs:
                    continue
                lab_i = max(k for k, c in enumerate(cs) if nz(text(c)) == labs[-1])
                j = lab_i + 1
                if not (0 <= j < len(cs)):
                    plan = None
                    break
                if re.match(r"^(합계|계)$", labs[0]):
                    tot = cs[j] if text(cs[j]).strip() == "" else None
                    continue
                if text(cs[j]).strip():
                    continue
                q = qty.get(labs[-1])
                if q is None:
                    plan = None
                    break
                plan.append((cs[j], q))
            if not plan:
                continue
            for c, q in plan:
                set_cell(c, f"{q:,}")
            if tot is not None and not text(tot).strip():
                set_cell(tot, f"{sum(q for _, q in plan):,}")
            self.issues.append(f"[셋팅] 표{i} 보유수량 {len(plan)}칸 = 조서 '주석' 종목 옆 수량 - 확인")

    def paren_renumber(self, tables):
        ""
        if os.environ.get("SPC_PAREN_RENUM", "1") == "0":
            return
        for t in tables:
            if not self.kind.get(id(t)) and not re.search(r"운\s*용\s*수\s*익|영\s*업\s*수\s*익", " ".join(text(c) for tr in list(t.iter("TR"))[:3] for c in cells(tr))):
                continue
            groups, cur = [], []
            for tr in t.iter("TR"):
                cs = cells(tr)
                if not cs:
                    continue
                l = text(cs[0])
                if re.match(r"^\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]|I{1,3}|IV|V|VI{0,3})\.", l):
                    groups.append(cur)
                    cur = []
                elif re.match(r"^\s*\(\d+\)", l):
                    cur.append(cs[0])
            groups.append(cur)
            for g_ in groups:
                nums = [int(re.match(r"^\s*\((\d+)\)", text(c)).group(1)) for c in g_]
                if len(nums) >= 2 and len(set(nums)) < len(nums) and nums[0] == 1:
                    for k, c in enumerate(g_, 1):
                        set_cell(c, re.sub(r"^(\s*)\(\d+\)", lambda m: f"{m.group(1)}({k})", text(c), count=1))
                    self.issues.append(f"[이름] 재무제표 괄호 번호 겹침 → 차례대로 다시 매김({len(g_)}줄) - 확인")

    def equity_stale_move(self, tables):
        n = equity_stale_rows(self.root, tables)
        for lab, v in n:
            self.issues.append(f"[정리] 자본변동표 당기 변동 줄 '{lab[:20]}' {v}: 직전 기 값이 남은 줄(기초+변동 ≠ 기말, 이 줄을 빼면 맞음) - 뺌")

    def equity_row_balance(self, tables):
        ""
        if os.environ.get("SPC_EQ_ROW_BAL", "1") == "0":
            return
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;", "", x)
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 5:
                continue
            h = [nz(text(c)) for c in cells(trs[0])]
            if not h or h[-1] not in ("총계", "합계") or "자본금" not in h:
                continue
            rows = [cells(tr) for tr in trs[1:] if len(cells(tr)) == len(h)]
            colvals = {j: {parse_num(text(cs[j])) for cs in rows if parse_num(text(cs[j]))} for j in range(1, len(h) - 1)}
            for cs in rows:
                if not re.match(r"^\s*[ⅠⅢⅣⅥ]\.", text(cs[0])):
                    continue
                tot = parse_num(text(cs[-1]))
                if tot is None:
                    continue
                parts = [(j, parse_num(text(cs[j])) if text(cs[j]).strip() != "-" else None) for j in range(1, len(h) - 1)]
                dash = [j for j, v in parts if v is None and text(cs[j]).strip() == "-"]
                if len(dash) != 1 or any(v is None and j not in dash for j, v in parts):
                    continue
                diff = tot - sum(v for j, v in parts if v is not None)
                if diff and diff in colvals.get(dash[0], set()):
                    set_cell(cs[dash[0]], fmt_num(diff))
                    self.issues.append(f"[셋팅] 표{i} 자본변동표 '{text(cs[0]).strip()[:20]}' {h[dash[0]]} = 총계 − 나머지 {fmt_num(diff)}(같은 열 다른 줄 값) - 확인")

    def holdings_note_block(self, tables):
        ""
        if os.environ.get("SPC_HOLD_NOTE", "1") == "0" or "주석" not in self.pool.wb.sheetnames:
            return
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;|㈜|\(주\)|주식회사", "", str(x)) if x is not None else ""
        ws = self.pool.wb["주석"]
        R = [list(r_) for r_ in ws.iter_rows(max_row=min(ws.max_row or 600, 600), max_col=min(ws.max_column or 12, 12), values_only=True)]
        blocks = []
        for r in range(len(R) - 2):
            row = R[r]
            for c in range(len(row) - 3):
                if nz(row[c]) == "종류" and nz(row[c + 1]) == "거래처" and re.match(r"^당.*말$", nz(row[c + 2])):
                    sub = [nz(x) for x in R[r + 1][c + 2:c + 6]]
                    rows, tot = {}, None
                    for row2 in R[r + 2:r + 40]:
                        a0, nm = nz(row2[c]), nz(row2[c + 1])
                        vals = [row2[k] for k in range(c + 2, min(c + 6, len(row2)))]
                        if not a0 and not nm and all(v is None for v in vals):
                            break
                        if re.match(r"^(합계|계)$", a0) or re.match(r"^(합계|계)$", nm):
                            tot = vals
                            break
                        if nm:
                            rows[nm] = vals
                    if rows:
                        blocks.append((sub, rows, tot))
        if not blocks:
            return
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 4:
                continue
            h = [nz(text(c)) for c in cells(trs[0])]
            if h[:2] != ["종류", "거래처"] or not re.match(r"^당.*말$", h[2] if len(h) > 2 else ""):
                continue
            sub = [nz(text(c)) for c in cells(trs[1])]
            ncur = sum(1 for x in sub[:len(sub) // 2])
            blk = next((b for b in blocks if b[0][:ncur] == sub[:ncur]), None)
            if blk is None:
                continue
            _, rows, tot = blk
            plan = []
            for tr in trs[2:]:
                cs = cells(tr)
                labs = [nz(text(c)) for c in cs if parse_num(text(c)) is None and text(c).strip() not in ("-", "")]
                nums = [c for c in cs if parse_num(text(c)) is not None or text(c).strip() in ("-", "")]
                if not labs or len(nums) < ncur:
                    plan = None
                    break
                if re.match(r"^(합계|계)$", labs[0]):
                    if tot is None:
                        plan = None
                        break
                    plan.append((nums[:ncur], tot[:ncur]))
                    continue
                v = rows.get(labs[-1])
                if v is None:
                    plan = None
                    break
                plan.append((nums[:ncur], v[:ncur]))
            if not plan:
                continue
            div = None
            for cs_, vs in plan:
                for c, v in zip(cs_, vs):
                    x = parse_num(text(c))
                    if x and isinstance(v, (int, float)) and v:
                        if abs(Decimal(str(v)) - x) <= 1:
                            div = Decimal(1)
                        elif abs(Decimal(str(v)) / 1000 - x) <= 1:
                            div = Decimal(1000)
                    if div:
                        break
                if div:
                    break
            if div is None:
                continue
            n = 0
            for cs_, vs in plan:
                for c, v in zip(cs_, vs):
                    if not isinstance(v, (int, float)):
                        continue
                    new = fmt_num((Decimal(str(v)) / div).quantize(Decimal(1), rounding="ROUND_HALF_UP"))
                    if text(c).strip() != new:
                        set_cell(c, new)
                        n += 1
            if n:
                self.frozen.add(id(t))
                self.issues.append(f"[셋팅] 표{i} 보유 명세 당기 {n}칸 = 조서 '주석' 같은 머리 블록(거래처 이름) - 확인")

    def shareholder_restore(self, tables):
        ""
        if os.environ.get("SPC_SH_RESTORE", "1") == "0":
            return
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;", "", str(x))
        try:
            btabs = list(load_dsd(self.prior_path)[1].iter("TABLE"))
        except Exception:
            return
        sig = lambda t: [nz(text(c)) for tr in list(t.iter("TR"))[:3] for c in cells(tr)]
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 4 or not re.match(r"^주주명", nz(text(cells(trs[0])[0]))):
                continue
            issued = None
            for x in reversed(tables[max(0, i - 3):i]):
                xt = [tr for tr in x.iter("TR") if cells(tr)]
                if len(xt) >= 2:
                    h = [nz(text(c)) for c in cells(xt[0])]
                    if "발행주식수" in h:
                        issued = parse_num(text(cells(xt[1])[h.index("발행주식수")])) if len(cells(xt[1])) > h.index("발행주식수") else None
                        break
            if not issued:
                continue
            tot = next((cells(tr) for tr in trs if nz(text(cells(tr)[0])) in ("합계", "계")), None)
            if not tot:
                continue
            cur_tot = parse_num(text(tot[-2])) if len(tot) >= 2 else None
            bt = next((x for x in btabs if sig(x) == sig(t)), None)
            if bt is None or cur_tot == issued:
                continue
            btr = [tr for tr in bt.iter("TR") if cells(tr)]
            btot = next((cells(tr) for tr in btr if nz(text(cells(tr)[0])) in ("합계", "계")), None)
            if not btot or parse_num(text(btot[-2])) != issued or len(btr) != len(trs):
                continue
            n = 0
            for tr, b_ in zip(trs, btr):
                cs, bc = cells(tr), cells(b_)
                if len(cs) != len(bc) or nz(text(cs[0])) != nz(text(bc[0])):
                    n = -1
                    break
            if n < 0:
                continue
            for tr, b_ in zip(trs[3:], btr[3:]):
                for c, d in zip(cells(tr)[1:], cells(b_)[1:]):
                    if text(c) != text(d):
                        set_cell(c, text(d))
                        n += 1
            if n:
                self.frozen.add(id(t))
                self.issues.append(f"[확인] 표{i} 주주 명세: 주식수 합계가 발행주식수 {fmt_num(issued)}와 달라 직전 보고서 값으로({n}칸) - 주식 변동 있으면 고칠 것")

    def capint_from_sheet(self, tables):
        ""
        if os.environ.get("SPC_CAPINT_SHEET", "1") == "0":
            return
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;", "", str(x)) if x is not None else ""
        t = next((x for x in tables if any(nz(text(cells(tr)[0])) == "손익계산서금융비용" for tr in x.iter("TR") if cells(tr))
                  and any("자본화" in nz(text(cells(tr)[0])) or "금융수수료" in nz(text(cells(tr)[0])) for tr in x.iter("TR") if cells(tr))), None)
        if t is None:
            return
        blk = None
        for ws in self.pool.wb.worksheets:
            ttl = " ".join(str(v) for row in ws.iter_rows(max_row=5, max_col=5, values_only=True) for v in row if isinstance(v, str))
            if not (re.search(r"건중|건설중", ws.title) or re.match(r"^C-\d", ws.title) or "건설중인자산" in ttl):
                continue
            R = [list(r_) for r_ in ws.iter_rows(max_row=min(ws.max_row or 80, 80), max_col=min(ws.max_column or 14, 14), values_only=True)]
            for r, row in enumerate(R):
                for c, v in enumerate(row[:-1]):
                    if nz(v) == "손익계산서금융비용" and isinstance(row[c + 1], (int, float)):
                        d = {}
                        for rr in R[max(0, r - 8):r + 1]:
                            if c + 1 < len(rr) and isinstance(rr[c], str) and isinstance(rr[c + 1], (int, float)) and not isinstance(rr[c + 1], bool):
                                d[nz(rr[c])] = Decimal(str(rr[c + 1]))
                        if len(d) >= 3:
                            blk = d
                            break
                if blk:
                    break
            if blk:
                break
        if not blk:
            return
        g = grid(t)
        pc = period_columns(g)
        rows = [(tr, row) for tr, row in g[1:] if row]
        curc = lambda row: next((c for c, a, b in row[1:] if not pc or pc[0][0] <= a <= pc[0][1]), None)
        div = None
        for tr, row in rows:
            c = curc(row)
            v = blk.get(nz(text(row[0][0])))
            x = parse_num(text(c)) if c is not None else None
            if v and x:
                div = Decimal(1) if abs(v - x) <= 1 else Decimal(1000) if abs(v / 1000 - x) <= 1 else div
                if div:
                    break
        if div is None:
            return
        n = 0
        for tr, row in rows:
            c = curc(row)
            v = blk.get(nz(text(row[0][0])))
            if c is None or v is None:
                continue
            new = fmt_num((v / div).quantize(Decimal(1), rounding="ROUND_HALF_UP"))
            if text(c).strip() != new:
                set_cell(c, new)
                n += 1
        try:
            _, br = load_dsd(self.prior_path)
            bt = next((x for x in br.iter("TABLE") if any(nz(text(cells(tr)[0])) == "손익계산서금융비용" for tr in x.iter("TR") if cells(tr))), None)
        except Exception:
            bt = None
        if bt is not None:
            have = [nz(text(cells(tr)[0])) for tr in t.iter("TR") if cells(tr)]
            btrs = [tr for tr in bt.iter("TR") if cells(tr)]
            for k, btr in enumerate(btrs):
                l = nz(text(cells(btr)[0]))
                if l in have or l not in blk:
                    continue
                prev_l = next((nz(text(cells(x)[0])) for x in reversed(btrs[:k]) if nz(text(cells(x)[0])) in have), None)
                anchor = next((tr for tr in t.iter("TR") if cells(tr) and nz(text(cells(tr)[0])) == prev_l), None)
                if anchor is None:
                    continue
                nt = copy.deepcopy(btr)
                cs = cells(nt)
                if len(cs) >= 3:
                    set_cell(cs[-1], text(cs[-2]))
                    set_cell(cs[-2], fmt_num((blk[l] / div).quantize(Decimal(1), rounding="ROUND_HALF_UP")))
                    p_ = self._parent(t, anchor)
                    p_.insert(list(p_).index(anchor) + 1, nt)
                    have.append(l)
                    n += 1
        if n:
            self.frozen.add(id(t))
            self.issues.append(f"[셋팅] 금융비용 자본화 표 당기 {n}칸 = 조서 건설중인자산 시트 블록(책임자 확인) - 확인")

    def fee_payable_from_note(self, tables):
        ""
        if self.sibling or os.environ.get("SPC_FEE_PAY_NOTE", "1") == "0" or "주석" not in self.pool.wb.sheetnames:
            return
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;", "", str(x)) if x is not None else ""
        num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
        R = list(self.pool.wb["주석"].iter_rows(max_row=min(self.pool.wb["주석"].max_row or 600, 600), max_col=14, values_only=True))
        blk = None
        for r0 in range(len(R) - 1):
            h1, h2 = [nz(v) for v in R[r0]], [nz(v) for v in R[r0 + 1]]
            if "구분" in h1 and "지급처" in h1 and "보수" in h2 and "보수미지급금" in h2:
                kb, kp = h2.index("보수"), h2.index("보수미지급금")
                rows = []
                for row in R[r0 + 2:r0 + 20]:
                    if not any(v is not None for v in row):
                        break
                    if nz(row[0]) in ("합계", "계"):
                        break
                    if num(row[kb]) and num(row[kp]):
                        rows.append((Decimal(str(row[kb])), Decimal(str(row[kp]))))
                if rows:
                    blk = rows
                    break
        if not blk:
            return
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 4 or "보수미지급금" not in [nz(text(c)) for c in cells(trs[1])]:
                continue
            body = [cells(tr) for tr in trs[2:]]
            tot = next((cs for cs in body if nz(text(cs[0])) in ("합계", "계")), None)
            det = [cs for cs in body if cs is not tot]
            if tot is None or len(det) != len(blk) or any(len(cs) < 4 for cs in det):
                continue
            ok = all(parse_num(text(cs[-4])) in (b_, None) or (parse_num(text(cs[-4])) or 0) == b_ for cs, (b_, p_) in zip(det, blk) if text(cs[-4]).strip() not in ("", "-")) \
                and all((parse_num(text(cs[-4])) or 0) == b_ for cs, (b_, p_) in zip(det, blk))
            if not ok:
                continue
            n = 0
            for cs, (b_, p_) in zip(det, blk):
                if not text(cs[-3]).strip():
                    set_cell(cs[-3], fmt_num(p_) if p_ else "-")
                    n += 1
            if n:
                vals = [parse_num(text(cs[-3])) for cs in det]
                if len(tot) >= 4 and all(v is not None or text(cs[-3]).strip() == "-" for v, cs in zip(vals, det)):
                    set_cell(tot[-3], fmt_num(sum(v or 0 for v in vals)))
                self.issues.append(f"[셋팅] 표{i} 보수 표 당기 보수미지급금 빈칸 {n}개 = 조서 '주석' 보수 블록(줄마다 보수 같음 확인)")

    def lender_residual(self, tables):
        ""
        if os.environ.get("SPC_LENDER_RESID", "1") == "0":
            return
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;", "", x)
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 4:
                continue
            h = [nz(text(c)) for c in cells(trs[0])]
            if not h or h[0] != "차입처":
                continue
            kc = next((k for k, x in enumerate(h) if CUR.search(x) and not PRE.search(x)), None)
            if kc is None:
                continue
            body = [cells(tr) for tr in trs[1:]]
            tot = next((cs for cs in body if nz(text(cs[0])) in ("합계", "계")), None)
            det = [cs for cs in body if cs is not tot and len(cs) == len(h)]
            if tot is None or len(det) < 2:
                continue
            off = len(h) - len(tot)
            if kc - off < 1:
                continue
            tv = parse_num(text(tot[kc - off]))
            cols = [cs[kc] for cs in det]
            blank = [c for c in cols if not text(c).strip()]
            vals = [parse_num(text(c)) for c in cols if c not in blank]
            if tv is None or len(blank) != 1 or any(v is None for v in vals):
                continue
            r_ = tv - sum(vals)
            if r_ > 0:
                set_cell(blank[0], fmt_num(r_))
                self.issues.append(f"[확인] 표{i} 차입처 표 빈 칸 = 합계 − 나머지 {fmt_num(r_)}(A에서 그 대주 줄을 못 찾음)")

    def interim_prev_header(self, tables):
        ""
        if self.annual is None or os.environ.get("SPC_INT_PREV_HDR", "1") == "0":
            return
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;", "", x)
        for i, t in enumerate(tables):
            for tr in list(t.iter("TR"))[:2]:
                cs = cells(tr)
                for k in range(len(cs) - 1):
                    if re.fullmatch(r"당(\d분기|반기|분기)말", nz(text(cs[k]))) and nz(text(cs[k + 1])) == "당기말":
                        set_cell(cs[k + 1], text(cs[k + 1]).replace("당기말", "전기말").replace("당 기 말", "전 기 말"))
                        self.issues.append(f"[정리] 표{i} 머리 '당기말' → '전기말'(반기·분기 비교 칸)")

    def capital_shares_from_bs(self, tables):
        ""
        if os.environ.get("SPC_CAP_SHARES", "1") == "0":
            return
        cap = next((p for p in self.pool.pairs if p["sheet"] == "BS" and re.sub(r"^[ⅠⅡⅢⅣⅤ]+\.\s*|\s", "", str(p["label"])) == "자본금" and p["cur"]), None)
        if cap is None:
            return
        C = Decimal(str(cap["cur"]))
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;", "", str(x))
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) != 2:
                continue
            h = [nz(text(c)) for c in cells(trs[0])]
            ks = next((k for k, x in enumerate(h) if x.startswith("발행주식")), None)
            kp = next((k for k, x in enumerate(h) if re.match(r"^1주당?금액", x)), None)
            kc = next((k for k, x in enumerate(h) if x.startswith("납입자본금")), None)
            if None in (ks, kp, kc) or len(cells(trs[1])) != len(h):
                continue
            cs = cells(trs[1])
            par = parse_num(text(cs[kp]))
            if not par or C % Decimal(str(par)) != 0:
                continue
            u = 1000 if "천원" in h[kc] else (table_unit(tables, i) if "원" not in h[kc] else 1)
            sh_new, cap_new = C / Decimal(str(par)), C / u
            if cap_new != cap_new.quantize(Decimal(1)):
                continue
            old = (parse_num(text(cs[ks])), parse_num(text(cs[kc])))
            if old == (sh_new, cap_new):
                continue
            set_cell(cs[ks], fmt_num(sh_new)); set_cell(cs[kc], fmt_num(cap_new))
            self.issues.append(f"[셋팅] 표{i} 자본금 개요: 납입자본금 {fmt_num(cap_new)} = 재무상태표 자본금, 발행주식수 {fmt_num(sh_new)} = 자본금 ÷ 1주당 {fmt_num(par)}원 - 확인")

    def rollforward_vertical(self, tables):
        ""
        if os.environ.get("SPC_RF_VERT", "1") == "0":
            return
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;", "", str(x)) if x is not None else ""
        for i, t in enumerate(tables):
            g = grid(t)
            pc = period_columns(g) if g else None
            if not pc or len(g) < 3:
                continue
            (ca, cb), (pa, pb) = pc
            rows = [(tr, row) for tr, row in g if row and not all(c.tag == "TH" for c, a, b in row)]
            labs = [nz(text(row[0][0])) for tr, row in rows]
            k0 = next((k for k, l in enumerate(labs) if re.fullmatch(r"기초(금액|잔액)?", l)), None)
            k1 = next((k for k, l in enumerate(labs) if re.fullmatch(r"기말(금액|잔액)?", l)), None)
            if k0 is None or (k1 is not None and k1 <= k0):
                continue
            cell = lambda row, lo, hi: next((c for c, a, b in row[1:] if lo <= a <= hi), None)
            cur0 = cell(rows[k0][1], ca, cb)
            if cur0 is None or text(cur0).strip():
                continue
            mids = rows[k0 + 1:(k1 if k1 is not None else len(rows))]
            pv = lambda row: parse_num(text(cell(row, pa, pb))) if cell(row, pa, pb) is not None else None
            p0 = pv(rows[k0][1])
            if p0 is None:
                continue
            p_end = pv(rows[k1][1]) if k1 is not None else None
            if p_end is None:
                ch = [pv(row) for tr, row in mids]
                if any(x is None and text(cell(row, pa, pb)).strip() not in ("", "-") for x, (tr, row) in zip(ch, mids)):
                    continue
                p_end = p0 + sum(x or 0 for x in ch)
            if p_end != 0:
                set_cell(cur0, fmt_num(p_end))
                self.issues.append(f"[셋팅] 표{i} 증감표 당기 기초 = 전기 기말 {fmt_num(p_end)} - 확인")
                continue
            rest = [cell(row, ca, cb) for tr, row in mids] + ([cell(rows[k1][1], ca, cb)] if k1 is not None else [])
            if all(c is None or text(c).strip() in ("", "-", "0") for c in rest):
                for c in [cur0] + rest:
                    if c is not None:
                        set_cell(c, "-")
                self.issues.append(f"[셋팅] 표{i} 증감표: 전기 말에 모두 소멸(기말 0) → 당기 칸 '-' - 확인")

    def rollforward_flat(self, tables):
        ""
        if self.annual is None or os.environ.get("SPC_RF_FLAT", "1") == "0":
            return
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;", "", str(x)) if x is not None else ""
        hdr = lambda t: [nz(text(c)) for c in (cells(next((tr for tr in t.iter("TR") if cells(tr)), None)) or [])]
        AT = list(self.annual.iter("TABLE"))
        for i, t in enumerate(tables):
            h = hdr(t)
            if len(h) < 4 or h[1] != "기초" or h[-1] != "기말":
                continue
            at = next((x for x in AT if hdr(x) == h), None)
            if at is None:
                continue
            amap = {nz(text(cells(tr)[0])): cells(tr) for tr in at.iter("TR") if cells(tr) and len(cells(tr)) == len(h)}
            for tr in [x for x in t.iter("TR") if cells(x)][1:]:
                cs = cells(tr)
                if len(cs) != len(h):
                    continue
                ac = amap.get(nz(text(cs[0])))
                if ac is None:
                    continue
                a_end, end, beg = parse_num(text(ac[-1])), parse_num(text(cs[-1])), parse_num(text(cs[1]))
                if a_end is None or end is None or a_end != end or beg == a_end:
                    continue
                set_cell(cs[1], text(ac[-1]))
                for c in cs[2:-1]:
                    set_cell(c, "-")
                self.issues.append(f"[셋팅] 표{i} '{text(cs[0]).strip()}' 증감: 기초 = 연차 기말, 기말이 같아 변동 '-' - 확인")

    def fund_fee_payable(self, tables):
        ""
        if self.sibling or os.environ.get("SPC_FUND_FEE_PAY", "1") == "0":
            return
        nz = lambda x: re.sub(r"[\s\xa0]|&cr;", "", str(x)) if x is not None else ""
        acc = {}
        for ws in self.pool.wb.worksheets:
            if ws.title in ("정산표", "분개", "합잔") or re.search(r"분개장", ws.title):
                continue
            acc_, tot_ = {}, []
            lastnum = lambda row, k: next((x for x in reversed(row[k + 1:]) if isinstance(x, (int, float)) and not isinstance(x, bool) and abs(x) >= 100), None)
            for row in ws.iter_rows(max_row=min(ws.max_row or 200, 200), max_col=min(ws.max_column or 10, 10), values_only=True):
                for k, v in enumerate(row):
                    if not isinstance(v, str):
                        continue
                    if re.match(r"^미지급.*보수$", nz(v)) and nz(v) not in acc_:
                        nv = lastnum(row, k)
                        if nv is not None:
                            acc_[nz(v)] = Decimal(str(nv))
                    elif re.match(r"^(\d+\.)?보수미지급금$", nz(v)):
                        nv = lastnum(row, k)
                        if nv is not None:
                            tot_.append(Decimal(str(nv)))
            acc_ = {k_: v_ for k_, v_ in acc_.items() if re.search(r"위탁|운용|판매|수탁|사무", k_)}
            if len(acc_) >= 4 and any(abs(t_ - sum(acc_.values())) < 1 for t_ in tot_):
                acc = acc_
                break
        def role_val(role):
            r = nz(role)
            if "일반사무" in r or "사무관리" in r:
                keys = [k for k in acc if "사무" in k]
            elif "판매" in r:
                keys = [k for k in acc if "판매" in k]
            elif "신탁" in r or "수탁" in r:
                keys = [k for k in acc if "수탁" in k and "사무" not in k]
            elif "운용" in r or "위탁" in r:
                keys = [k for k in acc if "위탁" in k or "운용" in k]
            else:
                return None
            return acc[keys[0]] if len(keys) == 1 else None
        if len(acc) < 4:
            return
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 4 or "보수미지급금" not in [nz(text(c)) for c in cells(trs[1])]:
                continue
            unit = table_unit(tables, i)
            plan, tot = [], None
            for tr in trs[2:]:
                cs = cells(tr)
                if nz(text(cs[0])) in ("합계", "계"):
                    tot = cs
                    continue
                if len(cs) != 6:
                    plan = None
                    break
                v = role_val(text(cs[0]))
                if v is None:
                    plan = None
                    break
                plan.append((cs, (v / unit).quantize(Decimal(1), rounding="ROUND_HALF_UP")))
            if not plan:
                continue
            party_pay = {}
            for cs, v in plan:
                cur_ = text(cs[3]).strip()
                if cur_ == "":
                    set_cell(cs[3], fmt_num(v))
                party_pay[re.sub(r"[\s\xa0]|㈜|\(주\)", "", text(cs[1]))] = text(cs[3]).strip()
            if tot is not None and len(tot) == 5 and text(tot[2]).strip() in ("", "-") or (tot is not None and len(tot) == 5 and parse_num(text(tot[2])) is not None and parse_num(text(tot[2])) != sum(parse_num(text(cs[3])) or 0 for cs, _ in plan) and any(text(cs[3]).strip() == fmt_num(v) for cs, v in plan)):
                vals = [parse_num(text(cs[3])) or 0 for cs, _ in plan]
                set_cell(tot[2], fmt_num(sum(vals)))
            self.issues.append(f"[셋팅] 표{i} 펀드 보수 표 당기 보수미지급금 = 조서 '미지급○○보수' 줄 - 확인")
            for j, t2 in enumerate(tables):
                trs2 = [tr for tr in t2.iter("TR") if cells(tr)]
                if not trs2 or [nz(text(c)) for c in cells(trs2[0])][:2] != ["지급처", "계정과목"]:
                    continue
                n2 = 0
                for tr in trs2[1:]:
                    cs = cells(tr)
                    if len(cs) == 4 and "미지급금" in nz(text(cs[1])) and text(cs[2]).strip() in ("", "-"):
                        pv = party_pay.get(re.sub(r"[\s\xa0]|㈜|\(주\)", "", text(cs[0])))
                        if pv:
                            set_cell(cs[2], pv)
                            n2 += 1
                if n2:
                    self.issues.append(f"[셋팅] 표{j} 특수관계자 미지급금 당기 {n2}칸 = 보수 표 보수미지급금 - 확인")
            break

    def rp_balance_interim(self, tables):
        ""
        if self.annual is None or os.environ.get("SPC_RP_BAL_INT", "1") == "0":
            return
        nz = lambda x: re.sub(r"[\s\xa0]|㈜|\(주\)|주식회사|&cr;", "", str(x)) if x is not None else ""
        hdr = lambda t: [nz(text(c)) for c in (cells(next((tr for tr in t.iter("TR") if cells(tr)), None)) or [])]
        is_bal = lambda h, cur: len(h) == 4 and h[0] == "특수관계자" and h[1] == "과목" and h[3] == "전기말" and (re.search(r"^당.*말$", h[2]) if cur else h[2] == "당기말")
        is_tx = lambda h: len(h) == 4 and h[0] == "특수관계자" and h[1] == "과목" and re.match(r"^당(\d분기|반기)$", h[2]) and re.match(r"^전(\d분기|반기)$", h[3])
        srcs = {}
        for ws in self.pool.wb.worksheets:
            if "특수관계자" not in ws.title:
                continue
            R = [list(r_) for r_ in ws.iter_rows(max_row=min(ws.max_row or 300, 300), max_col=min(ws.max_column or 12, 12), values_only=True)]
            for r, row in enumerate(R):
                for c in range(len(row) - 2):
                    if not (nz(row[c]) == "특수관계자" and nz(row[c + 1]) == "과목" and re.match(r"^당기\(원\)$", nz(row[c + 2]))):
                        continue
                    above = " ".join(x for rr in R[max(0, r - 4):r] for x in rr if isinstance(x, str))
                    kind = "bal" if ("채권" in above and "채무" in above) else "tx" if "거래" in above else None
                    if kind is None or kind in srcs:
                        continue
                    rows, total, party = [], None, None
                    for row2 in R[r + 1:]:
                        p_, it, v = row2[c], row2[c + 1], row2[c + 2]
                        if p_ is None and it is None and v is None:
                            if rows:
                                break
                            continue
                        if isinstance(p_, str) and nz(p_) in ("합계", "계"):
                            total = v
                            break
                        if isinstance(p_, str) and p_.strip():
                            party = p_
                        if isinstance(it, str) and isinstance(v, (int, float)) and party:
                            rows.append([nz(party), nz(it), Decimal(str(v)), False])
                    if rows and isinstance(total, (int, float)) and abs(sum(x[2] for x in rows) - Decimal(str(total))) < 1:
                        srcs[kind] = rows
        if not srcs:
            return
        AT = list(self.annual.iter("TABLE"))
        BT = []
        if "tx" in srcs and os.environ.get("SPC_RP_TX_INT", "1") != "0":
            try:
                BT = list(load_dsd(self.prior_path)[1].iter("TABLE"))
            except Exception:
                BT = []
        for i, t in enumerate(tables):
            h = hdr(t)
            if is_bal(h, True) and h[2] != "당기말" and "bal" in srcs:
                kind, ref = "bal", next((x for x in AT if is_bal(hdr(x), False)), None)
            elif is_tx(h) and "tx" in srcs and BT:
                kind, ref = "tx", next((x for x in BT if hdr(x) == h), None)
            else:
                continue
            if ref is None:
                continue
            src = srcs[kind]
            unit = table_unit(tables, i)
            plan, party, tot_tr = [], None, None
            for tr in [tr for tr in ref.iter("TR") if cells(tr)][1:]:
                cs = cells(tr)
                if nz(text(cs[0])) in ("합계", "계"):
                    tot_tr = tr
                    continue
                if len(cs) == 4:
                    party, acct = nz(text(cs[0])), nz(text(cs[1]))
                elif len(cs) == 3:
                    acct = nz(text(cs[0]))
                else:
                    plan = None
                    break
                plan.append((tr, party, acct))
            if not plan or tot_tr is None:
                continue
            for x in src:
                x[3] = False
            vals = []
            for tr, party, acct in plan:
                hit = [x for x in src if not x[3] and x[0] == party and x[1] == acct]
                if not hit:
                    hit = [x for x in src if not x[3] and x[1] == acct and x[0] not in {pp for _, pp, _ in plan}]
                    if len([x for x in hit if x[2]]) == 1:
                        hit = [x for x in hit if x[2]]
                if len(hit) != 1:
                    vals = None
                    break
                hit[0][3] = True
                vals.append(hit[0][2])
            if vals is None or any(x[2] and not x[3] for x in src):
                self.issues.append(f"[확인] 표{i} 특수관계자 {'채권·채무' if kind == 'bal' else '거래'}: 직전 줄 구성과 조서 블록이 맞지 않아 다시 짜지 않음")
                continue
            body = [tr for tr in t.iter("TR") if cells(tr)][1:]
            par_ = self._parent(t, body[0]) if body else None
            if par_ is None:
                continue
            for tr in body:
                p_ = self._parent(t, tr)
                if p_ is not None:
                    p_.remove(tr)
            q = lambda v: fmt_num((v / unit).quantize(Decimal(1), rounding="ROUND_HALF_UP"))
            for (tr, party, acct), v in list(zip(plan, vals)) + [((tot_tr, None, None), sum(vals))]:
                nt = copy.deepcopy(tr)
                cs = cells(nt)
                set_cell(cs[-1], text(cs[-2]))
                set_cell(cs[-2], q(v))
                par_.append(nt)
            self.frozen.add(id(t))
            self.issues.append(f"[셋팅] 표{i} 특수관계자 {'채권·채무' if kind == 'bal' else '거래'} = 직전 줄 구성 + 조서 블록 당기 값 + 직전 당기 → 전기 - 확인")

    def maturity_from_lenders(self, tables):
        ""
        if os.environ.get("SPC_MAT_LENDER", "1") == "0":
            return
        info = self.pool.info
        ce, pe = info.get("당기말"), info.get("전기말")
        if not ce:
            return
        todate = lambda d: d.date() if isinstance(d, dt.datetime) else d
        ce, pe = todate(ce), todate(pe) if pe else None
        nz = lambda x: re.sub(r"\s|&cr;", "", x)
        par = {c: p for p in self.root.iter() for c in p}
        def lead(t):
            p = par.get(t)
            if p is None:
                return ""
            kids = list(p)
            i = kids.index(t)
            return " ".join(text(k) for k in kids[max(0, i - 3):i])

        lend = None
        for t in tables:
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 3:
                continue
            h = [nz(text(c)) for c in cells(trs[0])]
            if not any(x == "만기" or x.startswith("만기") for x in h) or not any(re.search(r"당.*말", x) for x in h):
                continue
            jm = next(j for j, x in enumerate(h) if x.startswith("만기"))
            jc = next(j for j, x in enumerate(h) if re.search(r"당.*말", x))
            jp = next((j for j, x in enumerate(h) if re.search(r"전기말", x)), None)
            rows = []
            for tr in trs[1:]:
                cs = cells(tr)
                if len(cs) != len(h):
                    continue
                m = re.match(r"^\s*(20\d\d)[.\-/](\d{1,2})[.\-/](\d{1,2})\s*$", text(cs[jm]))
                if not m:
                    rows = None
                    break
                d = dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
                cv = parse_num(text(cs[jc])) if text(cs[jc]).strip() not in ("-", "") else Decimal(0)
                pv = (parse_num(text(cs[jp])) if text(cs[jp]).strip() not in ("-", "") else Decimal(0)) if jp is not None else None
                rows.append((d, cv, pv))
            if rows and len(rows) >= 2:
                lend = rows
                lunit = table_unit(tables, tables.index(t))
                break
        if not lend:
            return
        def bucket(h, d, at):
            yrs = (d - at).days / 365.25
            if re.search(r"1년(미만|이내)$", h):
                return yrs <= 1
            if re.search(r"1년초과5년(미만|이내|이하)", h) or re.search(r"1년~5년|1~5년", h):
                return 1 < yrs <= 5
            if re.search(r"5년초과", h):
                return yrs > 5
            return None
        n = 0
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 3:
                continue
            h = [nz(text(c)) for c in cells(trs[0])]
            if not (any(re.search(r"5년초과", x) for x in h) and any(re.search(r"1년(미만|이내)$", x) for x in h) and h[-1] in ("합계", "계")):
                continue
            prior_ = bool(re.search(r"<\s*전\s*기\s*말\s*>", re.sub(r"\s", " ", lead(t) + " " + (text(tables[i - 1]) if i and len(text(tables[i - 1])) < 60 else ""))))
            at = pe if prior_ else ce
            if at is None or (prior_ and any(p_ is None for _, _, p_ in lend)):
                continue
            unit = table_unit(tables, i)
            for tr in trs[1:]:
                cs = cells(tr)
                if len(cs) != len(h) or not re.search(r"^(장기)?차입금$", nz(text(cs[0]))):
                    continue
                tot = parse_num(text(cs[-1]))
                if tot is None:
                    continue
                vals = []
                for j in range(1, len(h) - 1):
                    s_ = Decimal(0)
                    for d, cv, pv in lend:
                        b_ = bucket(h[j], d, at)
                        if b_ is None:
                            vals = None
                            break
                        if b_:
                            s_ += (pv if prior_ else cv) or 0
                    if vals is None:
                        break
                    vals.append((s_ * lunit / unit).quantize(Decimal(1), rounding="ROUND_HALF_UP"))
                if not vals or sum(vals) != tot:
                    continue
                old = [text(c).strip() for c in cs[1:-1]]
                new = [fmt_num(v) for v in vals]
                if old != new:
                    for c, v in zip(cs[1:-1], new):
                        set_cell(c, v)
                    n += 1
                    self.issues.append(f"[셋팅] 표{i} 만기표 '{text(cs[0]).strip()}' = 차입금 명세 만기일로 구간 나눔({'전기말' if prior_ else '당기말'} 기준) - 확인")
            if n:
                for tr in trs[1:]:
                    cs = cells(tr)
                    if len(cs) == len(h) and re.search(r"합계", nz(text(cs[0]))):
                        for j in range(1, len(h)):
                            col = [parse_num(text(cells(r_)[j])) if text(cells(r_)[j]).strip() not in ("-", "") else Decimal(0) for r_ in trs[1:] if r_ is not tr and len(cells(r_)) == len(h)]
                            if all(v is not None for v in col):
                                set_cell(cs[j], fmt_num(sum(col)))

    def renamed_from_wp(self, tables):
        ""
        if os.environ.get("SPC_RENAME_WP", "1") == "0":
            return
        RX = re.compile(r"^\s*([^\s()][^()]{1,40}?)\s*\(\s*구\s*[,.]?\s*([^()]+?)\s*\)(?:\s*\(\s*주\s*\d+\s*\))*\s*$")
        nz = lambda x: re.sub(r"[\s\xa0]|주식회사|㈜|\(주\)", "", str(x))
        mp = {}
        for ws in self.pool.wb.worksheets:
            if ws.title in ("BS", "IS", "CF", "정산표", "분개", "합잔") or re.search(r"분개장", ws.title):
                continue
            for row in ws.iter_rows(max_row=min(ws.max_row or 800, 800), max_col=min(ws.max_column or 30, 30), values_only=True):
                for v in row:
                    if isinstance(v, str) and "구" in v:
                        m = RX.match(v)
                        if m and len(nz(m.group(2))) >= 3 and nz(m.group(1)) != nz(m.group(2)):
                            mp.setdefault(nz(m.group(2)), set()).add(re.sub(r"^\s*(?:\d+(?:[-.]\d+)*\.?|[가-하]\.)\s*", "", m.group(1)).strip())
        mp = {k: next(iter(v)) for k, v in mp.items() if len(v) == 1}
        if not mp:
            return
        n = 0
        for t in tables:
            if self.kind.get(id(t)) or id(t) in self.frozen:
                continue
            for tr in t.iter("TR"):
                cs = cells(tr)
                if not cs:
                    continue
                l = text(cs[0]).strip()
                fm = re.search(r"(\s*\(\s*주\s*\d+\s*\))+$", l)
                base_ = l[:fm.start()] if fm else l
                new = mp.get(nz(base_))
                if new:
                    set_cell(cs[0], new + (fm.group(0).strip() if fm else ""))
                    n += 1
        if n:
            self.issues.append(f"[정리] 주석 표 {n}줄: 조서의 '새 이름(구, 옛 이름)'대로 상호 변경 반영 - 확인")

    def roman_formula_fill(self, tables):
        ""
        if os.environ.get("SPC_ROMAN_FORMULA", "1") == "0":
            return
        RX = re.compile(r"\(\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ](?:\s*[+\-]\s*[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ])+)\s*\)")
        for i, t in enumerate(tables):
            g = grid(t)
            if not g or len(g) < 4:
                continue
            labs = [text(row[0][0]).strip() if row else "" for tr, row in g]
            if not any(RX.search(l) or "÷" in l for l in labs):
                continue
            rom = {}
            for k, l in enumerate(labs):
                m = re.match(r"^([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ])\.", l)
                if m:
                    rom.setdefault(m.group(1), k)
            for k, l in enumerate(labs):
                fq = re.search(r"\(\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ])\s*÷\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ])\s*\)", l)
                if fq and os.environ.get("SPC_ROMAN_RATIO", "1") != "0" and fq.group(1) in rom and fq.group(2) in rom:

                    for c, a, b in g[k][1][1:]:
                        tx = text(c).strip()
                        if tx and not re.match(r"^\(?-?[\d,.]+\)?\s*%$|^N/?A$", tx):
                            continue
                        get_ = lambda r_: next((parse_num(text(c2)) for c2, a2, b2 in g[rom[r_]][1] if a2 == a), None)
                        x_, y_ = get_(fq.group(1)), get_(fq.group(2))
                        if x_ is None or y_ is None:
                            continue
                        if y_ <= 0 and os.environ.get("SPC_RATIO_NA", "1") != "0":
                            new = "N/A"
                        else:
                            q_ = (x_ / y_ * 100).quantize(Decimal("0.01"), rounding="ROUND_HALF_UP")
                            new = f"({abs(q_):.2f}%)" if q_ < 0 else f"{q_:.2f}%"
                        if new != tx:
                            set_cell(c, new)
                            self.issues.append(f"[셋팅] 표{i} '{l[:20]}' = {fq.group(1)}÷{fq.group(2)} {new} - 확인")
                    continue
                f = RX.search(l)
                if not f or not re.match(r"^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]\.", l):
                    continue
                terms = re.findall(r"([+\-]?)\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ])", f.group(1))
                if any(r_ not in rom or rom[r_] >= k for _, r_ in terms):
                    continue
                for c, a, b in g[k][1][1:]:
                    if text(c).strip():
                        continue
                    tot, ok = Decimal(0), True
                    for sg, r_ in terms:
                        cc = next((c2 for c2, a2, b2 in g[rom[r_]][1] if a2 == a), None)
                        tx = text(cc).strip() if cc is not None else ""
                        v = Decimal(0) if tx == "-" else parse_num(tx)
                        if v is None:
                            ok = False
                            break
                        tot += -v if sg == "-" else v
                    if ok:
                        set_cell(c, fmt_num(tot))
                        self.issues.append(f"[셋팅] 표{i} '{l[:20]}' 빈칸 = 이름 속 식({f.group(1)})으로 계산 {fmt_num(tot)} - 확인")

    def cf_formula_label(self, tables):
        ""
        if os.environ.get("SPC_CF_FORMULA", "1") == "0":
            return
        t = next((x for x in tables if self.kind.get(id(x)) == "CF"), None)
        if t is None:
            return
        heads = []
        for tr in t.iter("TR"):
            cs = cells(tr)
            if not cs:
                continue
            l = text(cs[0])
            m = re.match(r"^\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ])\.", l)
            if not m:
                continue
            f = re.search(r"\(([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ](?:\s*[+\-]\s*[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ])+)\)", l)
            if f and re.search(r"현금의\s*(증감|증가|감소)", l):
                if re.search(r"-", f.group(1)) or not heads:
                    return
                want = "+".join(heads)
                if re.sub(r"\s", "", f.group(1)) != want:
                    set_cell(cs[0], l.replace(f.group(0), f"({want})", 1))
                    self.issues.append(f"[정리] 현금흐름표 '{l.strip()[:20]}' 괄호 번호를 앞 구역대로 ({want})로 맞춤 - 확인")
                return
            heads.append(m.group(1))

    def sibling_cf_increase(self):
        ""
        t = getattr(self, "_cf_tail_t", None)
        if t is None:
            return
        trs = [tr for tr in t.iter("TR") if cells(tr)]
        lab = lambda tr: text(cells(tr)[0])
        inc = next((tr for tr in trs if re.search(r"현금의\s*증가", lab(tr))), None)
        beg = next((tr for tr in trs if re.search(r"기초의\s*현금", lab(tr))), None)
        end = next((tr for tr in trs if re.search(r"기말의\s*현금", lab(tr))), None)
        if inc is None or beg is None or end is None:
            return
        for j in range(1, len(cells(inc))):
            if j < len(cells(end)) and j < len(cells(beg)) and not text(cells(inc)[j]).strip():
                ve = parse_num(text(cells(end)[j]))
                vb = parse_num(text(cells(beg)[j])) if text(cells(beg)[j]).strip() not in ("-", "") else Decimal(0)
                if ve is not None and vb is not None:
                    set_cell(cells(inc)[j], fmt_num(ve - vb))

    def sibling_won_blocks(self, tables):
        ""
        allp_ = os.environ.get("SPC_WON_BLOCK_ALL", "1") != "0"
        if not (self.sibling or allp_) or os.environ.get("SPC_SIB_WON_BLOCK", "1") == "0" or "주석" not in self.pool.wb.sheetnames:
            return
        ws = self.pool.wb["주석"]
        nz = lambda v: re.sub(r"[\s\xa0]", "", str(v)) if v is not None else ""
        key = lambda x: re.sub(r"^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.|^\d+\.|\(.*?\)", "", nz(x))
        vals = {}
        rows = list(ws.iter_rows(min_row=1, max_row=min(ws.max_row or 0, 800), max_col=12, values_only=True))
        for r, row in enumerate(rows):
            for c in range(len(row) - 2):
                if nz(row[c + 1]) == "원" and nz(row[c + 2]) == "천원":
                    for row2 in rows[r + 1:r + 40]:
                        lb, v = row2[c] if c < len(row2) else None, row2[c + 1] if c + 1 < len(row2) else None
                        if lb is None and v is None:
                            break
                        if isinstance(lb, str) and isinstance(v, (int, float)) and key(lb):
                            vals.setdefault(key(lb), v)
        if not vals:
            return
        n = 0
        for i, t in enumerate(tables):
            g = grid(t)
            if not g or len(g[0][1]) not in (2, 3):
                continue
            if not self.sibling and (len(g[0][1]) != 3 or id(t) in self.frozen or self.kind.get(id(t))):
                continue
            nh = len(g[0][1])
            unit = table_unit(tables, i)
            hit = []
            for tr, row in g[1:]:
                if len(row) != nh:
                    continue
                k_ = key(text(row[0][0]))
                if k_ in vals and not text(row[1][0]).strip():
                    hit.append((row[1][0], vals[k_]))
            if len(hit) < 2:
                continue
            for c, v in hit:
                d = (Decimal(str(v)) / unit).quantize(Decimal(1), rounding="ROUND_HALF_UP")
                set_cell(c, fmt_num(d) if d else "-")
                n += 1
            self.issues.append(f"[확인] {'첫 보고서 ' if self.sibling else ''}표{i}: 빈 칸 {len(hit)}개를 조서 '주석' 원·천원 블록(같은 줄 이름)으로 채움 - 확인")
        return n

    def sibling_rf_fill(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_RF_FILL", "1") == "0" or "주석" not in self.pool.wb.sheetnames:
            return
        nz = lambda v: re.sub(r"[\s\xa0]", "", str(v)) if v is not None else ""
        num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
        key = lambda l: "기초" if l.startswith("기초") else "증가" if l.startswith("증가") else "감소" if l.startswith("감소") else "기말" if l.startswith("기말") else None
        R = list(self.pool.wb["주석"].iter_rows(max_row=min(self.pool.wb["주석"].max_row or 600, 600), max_col=12, values_only=True))
        blocks = []
        for r0, row in enumerate(R):
            j = next((k for k, v in enumerate(row) if isinstance(v, str) and nz(v).startswith("기초")), None)
            if j is None:
                continue
            b_ = {}
            for row2 in R[r0:r0 + 8]:
                k_ = key(nz(row2[j])) if isinstance(row2[j], str) else None
                v_ = next((x for x in row2[j + 1:] if num(x)), None)
                if k_ and v_ is not None and k_ not in b_:
                    b_[k_] = v_
                if k_ == "기말":
                    break
            if "기말" in b_ and ("증가" in b_ or "감소" in b_):
                blocks.append(b_)
        if not blocks:
            return
        for i, t in enumerate(tables):
            g = grid(t)
            pc = period_columns(g) if g else None
            if not pc:
                continue
            (ca, cb), _ = pc
            rows = {}
            for tr, row in g:
                if row:
                    k_ = key(nz(text(row[0][0])))
                    c_ = next((c for c, a, b in row[1:] if ca <= a <= cb), None)
                    if k_ and c_ is not None and k_ not in rows:
                        rows[k_] = c_
            if "기말" not in rows or not ({"증가", "감소"} & set(rows)):
                continue
            end_ = parse_num(text(rows["기말"]))
            if not end_:
                continue
            unit = table_unit(tables, i)
            b_ = next((b for b in blocks if any(abs(Decimal(str(b["기말"])) / d - end_) < 1 for d in (1, unit))), None)
            if b_ is None:
                continue
            d = unit if abs(Decimal(str(b_["기말"])) / unit - end_) < 1 else 1
            n = 0
            for k_ in ("기초", "증가", "감소"):
                if k_ in rows and k_ in b_ and not text(rows[k_]).strip():
                    v = (Decimal(str(b_[k_])) / d).quantize(Decimal(1), rounding="ROUND_HALF_UP")
                    set_cell(rows[k_], fmt_num(v) if v else "-")
                    n += 1
            if n:
                self.issues.append(f"[셋팅] 첫 보고서 표{i} 증감표 빈칸 {n}개 = 조서 '주석' 증감 블록(기말 같음) - 확인")

    def sibling_shareholders(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_SH", "1") == "0" or "주석" not in self.pool.wb.sheetnames:
            return
        ws = self.pool.wb["주석"]
        nz = lambda v: re.sub(r"[\s\xa0]", "", str(v)) if v is not None else ""
        num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
        R = list(ws.iter_rows(max_row=min(ws.max_row or 600, 600), max_col=14, values_only=True))
        src, unit_src = [], 1
        for r0, row in enumerate(R):
            h = [nz(v) for v in row]
            j = next((k for k, v in enumerate(h) if v.startswith("주주")), None)
            if j is None or len(h) < j + 4 or not h[j + 1].startswith("주식") or not h[j + 2].startswith("자본금") or not h[j + 3].startswith("지분율"):
                continue
            if r0 and any("천원" in nz(v) for v in R[r0 - 1]):
                unit_src = 1000
            for row2 in R[r0 + 1:r0 + 20]:
                nm = row2[j]
                if not isinstance(nm, str) or not nz(nm) or nz(nm) in ("합계", "계"):
                    break
                if num(row2[j + 1]) or num(row2[j + 2]):
                    src.append((nm.strip(), row2[j + 1], row2[j + 2], row2[j + 3]))
            break
        if not src:
            return
        for i, t in enumerate(tables):
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            if len(trs) < 2:
                continue
            h = [nz(text(c)) for c in cells(trs[0])]
            if len(h) != 4 or not h[0].startswith("주주") or not h[1].startswith("주식") or not h[2].startswith("자본금") or not h[3].startswith("지분율"):
                continue
            body = [tr for tr in trs[1:] if len(cells(tr)) == 4 and nz(text(cells(tr)[0])) not in ("합계", "계")]
            if len(body) != len(src):
                continue
            unit = table_unit(tables, i)
            f_ = lambda v: fmt_num((Decimal(str(v)) * unit_src / unit).quantize(Decimal(1), rounding="ROUND_HALF_UP")) if num(v) else "-"
            for tr, (nm, q, cap, w) in zip(body, src):
                cs = cells(tr)
                dec = len(m.group(1)) if (m := re.search(r"\.(\d+)\s*%", text(cs[3]))) else 1
                set_cell(cs[0], nm); set_cell(cs[1], fmt_num(Decimal(str(q))) if num(q) else "-"); set_cell(cs[2], f_(cap))
                if num(w):
                    set_cell(cs[3], f"{Decimal(str(w)) * (100 if w <= 1 else 1):.{dec}f}%")
            self.issues.append(f"[확인] 첫 보고서 표{i} 주주 {len(src)}줄 = 조서 '주석' 자본금 블록(서식 SPC 주주 이름 바꿈) - 확인")
            return

    def sibling_bond_list(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_BOND", "1") == "0" or "주석" not in self.pool.wb.sheetnames:
            return
        ws = self.pool.wb["주석"]
        nz = lambda v: re.sub(r"[\s\xa0]", "", str(v)) if v is not None else ""
        num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
        R = list(ws.iter_rows(max_row=min(ws.max_row or 600, 600), max_col=14, values_only=True))
        bonds = []
        for r0, row in enumerate(R):
            h = [nz(v) for v in row]
            j = next((k for k, v in enumerate(h) if v.startswith("구분") and "회차" in v), None)
            if j is None:
                continue
            try:
                ci = {k: next(i for i, v in enumerate(h) if v.startswith(k)) for k in ("발행일", "만기일", "이자율", "액면금액")}
            except StopIteration:
                continue
            cb = next((i for i, v in enumerate(h) if v.startswith("비고")), None)
            for row2 in R[r0 + 1:r0 + 80]:
                nm = row2[j]
                if not isinstance(nm, str) or not nz(nm) or "합계" in nz(nm):
                    break
                if not num(row2[ci["액면금액"]]) or not isinstance(row2[ci["만기일"]], (dt.date, dt.datetime)):
                    break
                bonds.append((str(nm).strip(), row2[ci["발행일"]], row2[ci["만기일"]], row2[ci["이자율"]], row2[ci["액면금액"]], row2[cb] if cb is not None else None))
            break
        if not bonds:
            return
        d_ = lambda v: v.strftime("%Y-%m-%d") if isinstance(v, (dt.date, dt.datetime)) else str(v or "").strip()
        def rate(v):
            if not num(v):
                return str(v or "").strip()
            x = Decimal(str(v)) * (100 if abs(v) < 1 else 1)
            return f"{x:.3f}%"
        amt = lambda v: fmt_num(Decimal(str(v)).quantize(Decimal(1), rounding="ROUND_HALF_UP"))
        par = {c: p for p in self.root.iter() for c in p}
        done = None
        for i, t in enumerate(tables):
            trs = list(t.iter("TR"))
            if not trs:
                continue
            h = [nz(text(c)) for c in cells(trs[0])]
            if not ({"종류", "발행일", "만기일", "이자율"} <= set(h)) or len(h) < 6:
                continue
            k_cur = next((k for k, v in enumerate(h) if CUR.search(v)), None)
            if k_cur is None:
                continue
            blank = [tr for tr in trs[1:] if len(cells(tr)) == len(h) and not re.search(r"할인|할증|합\s*계", text(cells(tr)[0]))]
            if len(blank) != len(bonds):
                continue
            unit = table_unit(tables, i)
            sc = (lambda v: Decimal(str(v)) / 1000) if unit == 1000 and max(abs(b_[4]) for b_ in bonds) >= 1e10 else (lambda v: Decimal(str(v)))
            for tr, (nm, iss, mat, rt_, fv, note) in zip(blank, bonds):
                cs = cells(tr)
                m = re.match(r"(.+?)\s*(제\s*\d+\s*회.*)$", nm)
                kind, ser = (m.group(1).strip(), m.group(2).strip()) if m else (nm, "")
                vals = {0: kind, 1: ser, 2: d_(iss), 3: d_(mat), 4: rate(rt_), k_cur: amt(sc(fv))}
                if note and len(cs) > k_cur + 2:
                    vals[len(cs) - 1] = str(note).strip()
                for k, v in vals.items():
                    set_cell(cs[k], v)
            disc = Decimal(0)
            for tr in trs[1:]:
                cs = cells(tr)
                if cs and re.search(r"할인|할증", text(cs[0])) and len(cs) >= 2:
                    v = parse_num(text(cs[1]))
                    disc += Decimal(str(v)) if v is not None else 0
            tot_tr = next((tr for tr in trs if cells(tr) and nz(text(cells(tr)[0])) in ("합계", "계")), None)
            if tot_tr is not None and len(cells(tot_tr)) >= 2:
                set_cell(cells(tot_tr)[1], amt(sum(sc(b_[4]) for b_ in bonds) + disc))
            done = i
            self.issues.append(f"[확인] 첫 보고서 표{i} 유동화사채 내역 {len(bonds)}줄 = 조서 '주석' 유동화부채 블록(회차·발행일·만기일·이자율·액면), 합계 = 사채 + 할인차금 - 확인")
            break
        if done is None:
            return
        yrs = sorted({b_[2].year for b_ in bonds})
        if len(yrs) != 1:
            return
        for i in range(done + 1, min(done + 4, len(tables))):
            t = tables[i]
            trs = list(t.iter("TR"))
            if len(trs) != 2 or [nz(text(c)) for c in cells(trs[0])] not in (["기간", "금액"], ["연도", "금액"]):
                continue
            pre = " ".join("".join(e.itertext()) for e in list(par[t])[max(0, list(par[t]).index(t) - 3):list(par[t]).index(t)])
            if not re.search(r"사채", pre) or not re.search(r"상환", pre):
                continue
            cs = cells(trs[1])
            unit = table_unit(tables, i)
            sc = (lambda v: Decimal(str(v)) / 1000) if unit == 1000 and max(abs(b_[4]) for b_ in bonds) >= 1e10 else (lambda v: Decimal(str(v)))
            set_cell(cs[0], f"{yrs[0]}년"); set_cell(cs[1], amt(sum(sc(b_[4]) for b_ in bonds)))
            self.issues.append(f"[확인] 첫 보고서 표{i} 사채 상환 계획 = 만기 {yrs[0]}년 액면 합 - 확인")
            break

    def sibling_note_rows(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_NOTE_ROWS", "1") == "0" or "주석" not in self.pool.wb.sheetnames:
            return
        ws = self.pool.wb["주석"]
        nz = lambda v: re.sub(r"[\s\xa0]", "", str(v)) if v is not None else ""
        num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
        rows = list(ws.iter_rows(max_row=min(ws.max_row or 600, 600), max_col=14, values_only=True))
        blocks = []
        for r0, row in enumerate(rows):
            j0 = next((j for j, v in enumerate(row) if nz(v)), None)
            if j0 is None or not all(isinstance(v, str) for v in row[j0:] if v is not None):
                continue
            hd = [nz(v) for v in row[j0:]]
            kc = next((k for k, v in enumerate(hd) if v and CUR.search(v)), None)
            if kc is None:
                continue
            hd = hd[:kc + 1]
            if len(hd) < 3 or "" in hd:
                continue
            body = []
            for row2 in rows[r0 + 1:r0 + 30]:
                seg = list(row2[j0:j0 + len(hd)])
                if not any(nz(v) for v in seg):
                    break
                body.append(seg)
            if body:
                blocks.append((hd[:-1], body))
        if not blocks:
            return
        n = 0
        for i, t in enumerate(tables):
            trs = list(t.iter("TR"))
            if len(trs) < 2:
                continue
            h = [nz(text(c)) for c in cells(trs[0])]
            k_ = len(h)
            while k_ > 0 and (CUR.search(h[k_ - 1]) or PRE.search(h[k_ - 1])):
                k_ -= 1
            if k_ < 2 or k_ == len(h) or not CUR.search(h[k_]):
                continue
            m = next((b for hd, b in blocks if hd == h[:k_]), None)
            if m is None:
                continue
            body = [tr for tr in trs[1:] if len(cells(tr)) == len(h)]
            if len(body) != len(m) or len(body) != len(trs) - 1:
                continue
            unit = table_unit(tables, i)
            for tr, src in zip(body, m):
                for c, v in zip(cells(tr)[:k_ + 1], src):
                    if num(v) and not float(v).is_integer() and abs(v) < 1:
                        val = f"{Decimal(str(v)) * 100:.2f}%"
                    elif num(v):
                        d = Decimal(str(v))
                        if unit == 1000 and abs(d) >= 1000000000:
                            d = d / 1000
                        val = fmt_num(d.quantize(Decimal(1), rounding="ROUND_HALF_UP")) if d else "-"
                    else:
                        val = re.sub(r"\s+", " ", str(v or "").replace("\xa0", " ")).strip() or "-"
                    if nz(text(c)) != nz(val) and set_cell(c, val):
                        n += 1
            self.issues.append(f"[확인] 첫 보고서 표{i}: 본문 {len(body)}줄을 조서 '주석' 같은 머리 블록 값으로 채움(서식 SPC 이름·금액 바꿈) - 확인")
        return n

    def sibling_fee_payee(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_FEE_PAYEE", "1") == "0" or "주석" not in self.pool.wb.sheetnames:
            return
        ws = self.pool.wb["주석"]
        nz = lambda v: re.sub(r"[\s\xa0]", "", str(v)) if v is not None else ""
        role = lambda v: re.sub(r"^자산(?=판매)", "", nz(v))
        rows = list(ws.iter_rows(max_row=min(ws.max_row or 600, 600), max_col=12, values_only=True))
        got = {}
        for r0, row in enumerate(rows):
            for j in range(len(row) - 2):
                if nz(row[j]) == "구분" and nz(row[j + 1]) == "지급처" and (nz(row[j + 2]).startswith("보수") or CUR.search(nz(row[j + 2]) or "x")):
                    for row2 in rows[r0 + 1:r0 + 10]:
                        k_, nm = row2[j], row2[j + 1]
                        if not got and not nz(k_) and not nz(nm):
                            continue
                        if not isinstance(k_, str) or not isinstance(nm, str) or not nz(k_):
                            break
                        got[role(k_)] = (re.sub(r"\s+", " ", k_.replace("\xa0", " ")).strip(), nm.strip())
                    break
            if got:
                break
        if len(got) < 2:
            return
        n = 0
        for i, t in enumerate(tables):
            head = " ".join(text(c) for tr in list(t.iter("TR"))[:2] for c in cells(tr))
            if not (re.search(r"지\s*급\s*처", head) and re.search(r"보\s*수", head)):
                continue
            for tr in t.iter("TR"):
                cs = cells(tr)
                if len(cs) < 3:
                    continue
                g = got.get(role(text(cs[0])))
                if not g:
                    continue
                if nz(text(cs[1])) != nz(g[1]) and set_cell(cs[1], g[1]):
                    n += 1
                if nz(text(cs[0])) != nz(g[0]):
                    set_cell(cs[0], g[0])
            if n:
                self.issues.append(f"[확인] 첫 보고서 표{i} 보수 표 지급처 {n}칸 = 조서 '주석' 블록 이름(서식 SPC 회사 이름 바꿈) - 상호 확인")
            return

    def sibling_fee_payable(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_FEE_PAY", "1") == "0" or "주석" not in self.pool.wb.sheetnames:
            return
        ws = self.pool.wb["주석"]
        nz = lambda v: re.sub(r"[\s\xa0]", "", str(v)) if v is not None else ""
        blk, r0 = None, None
        for r in range(1, min(ws.max_row, 600) + 1):
            for c in range(1, 8):
                if nz(ws.cell(r, c).value) == "지급처" and nz(ws.cell(r, c + 1).value) == "계정과목" and CUR.search(nz(ws.cell(r, c + 2).value) or "x"):
                    blk, r0 = c, r
                    break
            if blk:
                break
        if not blk:
            return
        rows = []
        for r in range(r0 + 1, r0 + 40):
            pa, ac, v = ws.cell(r, blk).value, ws.cell(r, blk + 1).value, ws.cell(r, blk + 2).value
            if pa is None and ac is None and v is None:
                break
            if not isinstance(v, (int, float)) or not isinstance(ac, str):
                return
            rows.append((str(pa).replace("\xa0", " ").strip() if isinstance(pa, str) and pa.strip() else None, ac.strip(), v))
        if len(rows) < 2 or rows[0][0] is None:
            return

        bs_ = next((p["cur"] for p in self.pool.pairs if p["sheet"] == "BS" and "보수미지급금" in re.sub(r"\s", "", str(p["label"])) and p["cur"]), None)
        tot_ = rows[-2][2] if len(rows) >= 2 and rows[-2][0] and re.search(r"합\s*계", rows[-2][0]) else None
        add_tot = False
        if tot_ is None and os.environ.get("SPC_SIB_FEE_TOT", "1") != "0" and len(rows) >= 4 and len(rows) % 2 == 0 \
                and all(r_[0] for r_ in rows[0::2]) and not any(r_[0] for r_ in rows[1::2]):
            tot_ = sum(r_[2] for r_ in rows[0::2])
            add_tot = True
        if not bs_ or not tot_:
            return
        ratio_ = float(bs_) / float(tot_)
        if 0.5 < ratio_ < 2:
            src_won = True
        elif 500 < ratio_ < 2000:
            src_won = False
        else:
            return
        if not src_won:
            rows = [(pa, ac, v * 1000) for pa, ac, v in rows]
        if add_tot:
            rows = rows + [(None, "미지급금계", sum(r_[2] for r_ in rows[0::2])), (None, "보수계", sum(r_[2] for r_ in rows[1::2]))]
        kblk = next((c for c in range(blk + 3, 30) if nz(ws.cell(r0, c).value) == "지급처" and nz(ws.cell(r0, c + 1).value) == "계정과목"), None)
        krows = None
        if kblk:
            kv = [ws.cell(r0 + 1 + k, kblk + 2).value for k in range(len(rows))]
            if all(isinstance(x, (int, float)) for x in kv) and all(abs(x - r_[2] / 1000) < 1.01 for x, r_ in zip(kv, rows)):
                krows = kv
        for i, t in enumerate(tables):
            g = grid(t)
            nh = len(g[0][1]) if g else 0
            if not g or [nz(text(c)) for c, a, b in g[0][1]][:2] != ["지급처", "계정과목"] or nh not in (3, 4):
                continue
            trs = list(t.iter("TR"))
            body = trs[1:]
            if len(body) < 2:
                continue
            unit = table_unit(tables, i)
            tpl_full = next((tr for tr in body if len(cells(tr)) == nh), None)
            tpl_half = next((tr for tr in body if len(cells(tr)) == nh - 1), None)
            if tpl_full is None or tpl_half is None:
                continue
            parent = self._parent(t, body[0])
            pos = list(parent).index(body[0])
            for tr in body:
                p2 = self._parent(t, tr)
                if p2 is not None:
                    p2.remove(tr)
            fmtv = lambda v: fmt_num((Decimal(str(v)) / unit).quantize(Decimal(1), rounding="ROUND_HALF_UP")) if v else "-"
            if krows and unit == 1000:
                rows_ = [(pa, ac, kv_ * 1000) for (pa, ac, v), kv_ in zip(rows, krows)]
            else:
                rows_ = rows
            new = []
            for k, (pa, ac, v) in enumerate(rows_):
                if pa:
                    span = 1 + next((j for j, x in enumerate(rows_[k + 1:]) if x[0]), len(rows_) - k - 1)
                    tr = copy.deepcopy(tpl_full)
                    cs = cells(tr)
                    if span > 1:
                        cs[0].set("ROWSPAN", str(span))
                    elif "ROWSPAN" in cs[0].attrib:
                        del cs[0].attrib["ROWSPAN"]
                    set_cell(cs[0], pa); set_cell(cs[1], ac); set_cell(cs[2], fmtv(v))
                    self._wp_names = getattr(self, "_wp_names", set()) | {re.sub(r"주식회사|㈜|\(주\)|유한회사|\(유\)|\s", "", pa)}
                    for c_ in cs[3:]:
                        set_cell(c_, "-")
                else:
                    tr = copy.deepcopy(tpl_half)
                    cs = cells(tr)
                    set_cell(cs[0], ac); set_cell(cs[1], fmtv(v))
                    for c_ in cs[2:]:
                        set_cell(c_, "-")
                new.append(tr)
            for k, tr in enumerate(new):
                parent.insert(pos + k, tr)
            self.issues.append(f"[확인] 첫 보고서 표{i} 보수 미지급금 표를 조서 '주석' 블록으로 다시 짬({len(rows)}줄) - 지급처 회사 이름(상호 변경 여부)·계정과목 확인")
            return

    def sibling_asset_mix(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_ASSET_MIX", "1") == "0":
            return
        BS = [p for p in self.pool.pairs if p["sheet"] == "BS"]
        tot = next((p["cur"] for p in BS if re.sub(r"\s", "", str(p["label"])) == "자산총계"), None)
        SEC = re.compile(r"^(지분증권|채무증권|수익증권|대출채권|파생상품|어음|집합투자증권)$")
        secs = [(re.sub(r"\s", "", str(p["label"])), p["cur"]) for p in BS if p.get("col") == 0 and SEC.match(re.sub(r"\s", "", str(p["label"]))) and p["cur"]]
        if not tot or not secs:
            return
        for i, t in enumerate(tables):
            trs = list(t.iter("TR"))
            if len(trs) < 4 or not re.search(r"비\s*율", text(t)):
                continue
            body = [tr for tr in trs if cells(tr) and re.sub(r"\s", "", text(cells(tr)[0])).startswith("현금및예치금")]
            tot_tr = next((tr for tr in trs if cells(tr) and re.sub(r"\s", "", text(cells(tr)[0])) in ("합계", "계")), None)
            if len(body) != 1 or tot_tr is None or len(cells(body[0])) not in (3, 5) or len(cells(tot_tr)) != len(cells(body[0])):
                continue
            unit = table_unit(tables, i)
            cash_tr = body[0]
            parent = self._parent(t, cash_tr)
            kids = list(parent)
            a_, b_ = kids.index(cash_tr), kids.index(tot_tr) if tot_tr in kids else None
            if b_ is None or b_ <= a_:
                continue
            for tr in kids[a_ + 1:b_]:
                parent.remove(tr)
            amt = lambda v: Decimal(str(v)) / unit if unit != 1 else Decimal(str(v))
            fmtd = lambda v: fmt_num(amt(v).quantize(Decimal(1), rounding="ROUND_HALF_UP"))
            pct = lambda v: f"{(Decimal(str(v)) / Decimal(str(tot)) * 100).quantize(Decimal('0.01'), rounding='ROUND_HALF_UP')}%"
            cash = Decimal(str(tot)) - sum(Decimal(str(v)) for _, v in secs)
            note = self._asset_mix_note(Decimal(str(tot)) / unit) if os.environ.get("SPC_MIX_NOTE", "1") != "0" else None
            if note:
                (cnm, cv, cp_), rest, (tv, tp) = note[0], note[1:-1], note[-1]
                fmtd = lambda v: fmt_num(Decimal(str(v)).quantize(Decimal(1), rounding="ROUND_HALF_UP"))
                pfx = lambda r_: f"{(Decimal(str(r_)) * 100).quantize(Decimal('0.01'), rounding='ROUND_HALF_UP')}%"
                cs = cells(cash_tr)
                set_cell(cs[1], fmtd(cv)); set_cell(cs[2], pfx(cp_ if cp_ is not None else Decimal(str(cv)) / Decimal(str(tv))))
                for c_ in cs[3:]:
                    set_cell(c_, "-")
                pos = list(parent).index(cash_tr)
                for k, (nm, v, r_) in enumerate(rest):
                    tr = copy.deepcopy(cash_tr)
                    c2 = cells(tr)
                    set_cell(c2[0], nm); set_cell(c2[1], fmtd(v)); set_cell(c2[2], pfx(r_ if r_ is not None else Decimal(str(v)) / Decimal(str(tv))))
                    parent.insert(pos + 1 + k, tr)
                ct = cells(tot_tr)
                set_cell(ct[1], fmtd(tv)); set_cell(ct[2], "100.00%")
                for c_ in ct[3:]:
                    set_cell(c_, "-")
                self.issues.append(f"[확인] 첫 보고서 표{i} 투자신탁재산 구성: 조서 '주석' 시트 블록 값({len(rest)}줄 + 현금·합계) - 구분·주석 표기 확인")
                return
            cs = cells(cash_tr)
            set_cell(cs[1], fmtd(cash)); set_cell(cs[2], pct(cash))
            for c_ in cs[3:]:
                set_cell(c_, "-")
            pos = list(parent).index(cash_tr)
            for k, (nm, v) in enumerate(secs):
                tr = copy.deepcopy(cash_tr)
                c2 = cells(tr)
                set_cell(c2[0], nm); set_cell(c2[1], fmtd(v)); set_cell(c2[2], pct(v))
                parent.insert(pos + 1 + k, tr)
            ct = cells(tot_tr)
            set_cell(ct[1], fmtd(tot)); set_cell(ct[2], "100.00%")
            for c_ in ct[3:]:
                set_cell(c_, "-")
            self.issues.append(f"[확인] 첫 보고서 표{i} 투자신탁재산 구성: 조서 BS로 다시 짬(증권 {len(secs)}줄, 현금및예치금 = 자산총계 − 증권, 미수이자 등 포함) - 구분·주석 표기 확인")
            return

    def _asset_mix_note(self, tot_u):
        ""
        if "주석" not in self.pool.wb.sheetnames:
            return None
        ws = self.pool.wb["주석"]
        num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
        rows = list(ws.iter_rows(max_row=min(ws.max_row or 600, 600), max_col=12, values_only=True))
        for r0, row in enumerate(rows):
            for j, v in enumerate(row[:6]):
                if not (isinstance(v, str) and re.sub(r"\s", "", v).startswith("현금및예치금") and j + 1 < len(row) and num(row[j + 1])):
                    continue
                out = []
                for row2 in rows[r0:r0 + 12]:
                    nm = row2[j]
                    if not isinstance(nm, str) or not num(row2[j + 1]):
                        break
                    rt = row2[j + 2] if j + 2 < len(row2) and num(row2[j + 2]) and 0 <= row2[j + 2] <= 1 else None
                    n_ = re.sub(r"\s", "", nm)
                    if n_ in ("합계", "계"):
                        tv = Decimal(str(row2[j + 1]))
                        if len(out) >= 2 and tot_u and abs(tv - tot_u) <= abs(tot_u) * Decimal("0.05"):
                            return out + [(tv, rt)]
                        break
                    out.append((nm.strip(), row2[j + 1], rt))
        return None

    def sibling_debt_holdings(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_DEBT_HOLD", "1") == "0" or "주석" not in self.pool.wb.sheetnames:
            return
        BS = [p for p in self.pool.pairs if p["sheet"] == "BS"]
        lab = lambda p: re.sub(r"\s", "", str(p["label"]))
        if not any(lab(p) == "채무증권" and p["cur"] for p in BS) or any(lab(p) == "지분증권" and p["cur"] for p in BS):
            return
        ws = self.pool.wb["주석"]
        nz = lambda v: re.sub(r"[\s\xa0]", "", str(v)) if v is not None else ""
        num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
        R = list(ws.iter_rows(max_row=min(ws.max_row or 600, 600), max_col=14, values_only=True))
        rows, tot = [], None
        for r0, row in enumerate(R[:-1]):
            j = next((k for k, v in enumerate(row) if nz(v) == "종류"), None)
            if j is None or nz(row[j + 1] if j + 1 < len(row) else None) not in ("거래처", "회사명"):
                continue
            h2 = [nz(v) for v in R[r0 + 1]]
            try:
                ci = {k: h2.index(k) for k in ("취득일", "만기일", "이자율", "취득가액", "장부가액")}
            except ValueError:
                continue
            kind = None
            for row2 in R[r0 + 2:r0 + 60]:
                if nz(row2[j]) in ("합계", "계"):
                    tot = (row2[ci["취득가액"]], row2[ci["장부가액"]])
                    break
                if nz(row2[j]):
                    kind = str(row2[j]).strip()
                nm = row2[j + 1]
                if not isinstance(nm, str) or not num(row2[ci["장부가액"]]):
                    break
                rows.append((kind or "채무증권", nm.strip(), row2[ci["취득일"]], row2[ci["만기일"]], row2[ci["이자율"]], row2[ci["취득가액"]], row2[ci["장부가액"]]))
            break
        if not rows or tot is None or not all(num(x) for x in tot):
            return
        t = next((x for x in tables if re.search(r"종\s*목", " ".join(text(c) for tr in list(x.iter("TR"))[:1] for c in cells(tr)))
                  and re.search(r"보\s*유\s*수\s*량", text(x)) and re.search(r"취\s*득\s*가\s*액", text(x))), None)
        if t is None:
            return
        par = {c: p for p in self.root.iter() for c in p}
        sp = par.get(t)
        kids = list(sp)
        i = kids.index(t)
        caps = [e for e in kids[max(0, i - 3):i] if e.tag == "P" and "지분증권" in "".join(e.itertext())]
        cur_h = next((text(c) for tr in list(t.iter("TR"))[:1] for c in cells(tr) if CUR.search(text(c))), "당기말")
        k_ = lambda v: fmt_num(Decimal(str(v)).quantize(Decimal(1), rounding="ROUND_HALF_UP"))
        d_ = lambda v: v.strftime("%Y-%m-%d") if isinstance(v, (dt.date, dt.datetime)) else str(v or "").strip()
        rt = lambda v: f"{Decimal(str(v)) * 100:.2f}%" if num(v) and abs(v) < 1 else str(v or "").replace("\xa0", "").strip()
        A = lambda tag, txt, **kw: (lambda e: (e.attrib.update({k2: str(v2) for k2, v2 in kw.items()}), setattr(e, "text", txt), e)[2])(ET.Element(tag))
        W = int(t.attrib.get("WIDTH", "600") or 600)
        ws_ = [0.10, 0.30, 0.11, 0.11, 0.08, 0.15, 0.15]
        cg = ET.Element("COLGROUP", {"WIDTH": str(W)})
        for w in ws_:
            cg.append(A("COL", None, WIDTH=int(W * w)))
        thead, tbody = ET.Element("THEAD"), ET.Element("TBODY")
        h1, h2e = ET.SubElement(thead, "TR"), ET.SubElement(thead, "TR")
        for nm_ in ("종 류", "회사명", "취득일", "만기일", "이자율"):
            h1.append(A("TH", nm_, ROWSPAN=2, VALIGN="MIDDLE"))
        h1.append(A("TH", cur_h, COLSPAN=2, VALIGN="MIDDLE"))
        for nm_ in ("취득가액", "장부가액"):
            h2e.append(A("TH", nm_, VALIGN="MIDDLE"))
        kinds = [r_[0] for r_ in rows]
        for j, r_ in enumerate(rows):
            tr = ET.SubElement(tbody, "TR")
            if j == 0 or kinds[j] != kinds[j - 1]:
                n_ = sum(1 for _ in itertools.takewhile(lambda x: x == kinds[j], kinds[j:]))
                tr.append(A("TD", kinds[j], ROWSPAN=n_, ALIGN="CENTER", VALIGN="MIDDLE"))
            tr.append(A("TD", r_[1], ALIGN="LEFT", VALIGN="MIDDLE"))
            tr.append(A("TD", d_(r_[2]), ALIGN="CENTER", VALIGN="MIDDLE"))
            tr.append(A("TD", d_(r_[3]), ALIGN="CENTER", VALIGN="MIDDLE"))
            tr.append(A("TD", rt(r_[4]), ALIGN="CENTER", VALIGN="MIDDLE"))
            tr.append(A("TD", k_(r_[5]), ALIGN="RIGHT", VALIGN="MIDDLE"))
            tr.append(A("TD", k_(r_[6]), ALIGN="RIGHT", VALIGN="MIDDLE"))
        tr = ET.SubElement(tbody, "TR")
        tr.append(A("TD", "합 계", COLSPAN=5, ALIGN="CENTER", VALIGN="MIDDLE"))
        tr.append(A("TD", k_(tot[0]), ALIGN="RIGHT", VALIGN="MIDDLE"))
        tr.append(A("TD", k_(tot[1]), ALIGN="RIGHT", VALIGN="MIDDLE"))
        for ch in list(t):
            if ch.tag in ("THEAD", "TBODY", "COLGROUP"):
                t.remove(ch)
        t.append(cg)
        t.append(thead)
        t.append(tbody)
        for e in caps:
            for x in e.iter():
                for at in ("text", "tail"):
                    v = getattr(x, at)
                    if v and "지분증권" in v:
                        setattr(x, at, v.replace("지분증권", "채무증권"))
        self.issues.append(f"[확인] 첫 보고서 채무증권 명세 표: 서식 지분증권 표를 조서 '주석' 블록으로 다시 짬({len(rows)}종목) - 회사 정식 상호·(주) 표기 확인")

    def sibling_equity_holdings(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_SIB_EQ_HOLD", "1") == "0" or "신탁명세부정리" not in self.pool.wb.sheetnames:
            return
        ws = self.pool.wb["신탁명세부정리"]
        rows, kinds = [], set()
        hdr = None
        for r in range(1, min(ws.max_row, 400) + 1):
            vals = [ws.cell(r, c).value for c in range(1, 20)]
            if hdr is None and any(isinstance(v, str) and "종목명" in v for v in vals):
                hdr = {re.sub(r"\s", "", str(v)): i for i, v in enumerate(vals) if isinstance(v, str)}
                continue
            k = vals[1]
            if isinstance(k, str) and k.strip():
                kinds.add(re.sub(r"\s", "", k))
            if hdr and k and re.sub(r"\s", "", str(k)) == "지분증권":
                g_ = lambda name: vals[hdr[name]] if name in hdr else None
                nm, cost, fv, w = g_("종목명"), g_("취득가"), g_("시가평가액"), g_("종목비")
                if isinstance(nm, str) and isinstance(cost, (int, float)) and isinstance(fv, (int, float)):
                    rows.append((nm.strip(), cost, fv, w if isinstance(w, (int, float)) else None))
        if not rows or "채무증권" in kinds:
            return
        t = next((x for x in tables if re.search(r"회사명", text(x)) and re.search(r"이자율", text(x)) and re.search(r"취득가액", text(x))), None)
        if t is None:
            return
        par = {c: p for p in self.root.iter() for c in p}
        sp = par.get(t)
        kids = list(sp)
        i = kids.index(t)
        caps = [e for e in kids[max(0, i - 3):i] if e.tag == "P" and "채무증권" in "".join(e.itertext())]
        if not caps:
            return
        unit = 1000
        cur_h = next((text(c) for tr in list(t.iter("TR"))[:1] for c in cells(tr) if CUR.search(text(c))), "당기말")
        k_ = lambda v: fmt_num(Decimal(str(round(v / unit))))
        A = lambda tag, txt, **kw: (lambda e: (e.attrib.update({k2: str(v2) for k2, v2 in kw.items()}), setattr(e, "text", txt), e)[2])(ET.Element(tag))
        thead, tbody = ET.Element("THEAD"), ET.Element("TBODY")
        h1, h2 = ET.SubElement(thead, "TR"), ET.SubElement(thead, "TR")
        for nm_ in ("구분", "종목", "보유수량"):
            h1.append(A("TH", nm_, ROWSPAN=2, VALIGN="MIDDLE"))
        h1.append(A("TH", cur_h, COLSPAN=3, VALIGN="MIDDLE"))
        for nm_ in ("취득가액", "장부금액", "종목비중"):
            h2.append(A("TH", nm_, VALIGN="MIDDLE"))
        for j, (nm, cost, fv, w) in enumerate(rows):
            tr = ET.SubElement(tbody, "TR")
            if j == 0:
                tr.append(A("TD", "지분증권", ROWSPAN=len(rows), ALIGN="CENTER", VALIGN="MIDDLE"))
            tr.append(A("TD", nm, ALIGN="LEFT", VALIGN="MIDDLE"))
            tr.append(A("TD", "", ALIGN="RIGHT", VALIGN="MIDDLE"))
            tr.append(A("TD", k_(cost), ALIGN="RIGHT", VALIGN="MIDDLE"))
            tr.append(A("TD", k_(fv), ALIGN="RIGHT", VALIGN="MIDDLE"))
            tr.append(A("TD", f"{w:.2f}%" if w is not None else "", ALIGN="RIGHT", VALIGN="MIDDLE"))
        tr = ET.SubElement(tbody, "TR")
        tr.append(A("TD", "합 계", COLSPAN=2, ALIGN="CENTER", VALIGN="MIDDLE"))
        tr.append(A("TD", "", ALIGN="RIGHT", VALIGN="MIDDLE"))
        tr.append(A("TD", k_(sum(r_[1] for r_ in rows)), ALIGN="RIGHT", VALIGN="MIDDLE"))
        tr.append(A("TD", k_(sum(r_[2] for r_ in rows)), ALIGN="RIGHT", VALIGN="MIDDLE"))
        ws_ = [r_[3] for r_ in rows]
        tr.append(A("TD", f"{sum(ws_):.2f}%" if all(x is not None for x in ws_) else "", ALIGN="RIGHT", VALIGN="MIDDLE"))
        for ch in list(t):
            if ch.tag in ("THEAD", "TBODY", "COLGROUP"):
                t.remove(ch)
        t.append(thead)
        t.append(tbody)
        for e in caps:
            for x in e.iter():
                if x.text:
                    x.text = x.text.replace("채무증권", "지분증권")
                if x.tail:
                    x.tail = x.tail.replace("채무증권", "지분증권")
        self.issues.append(f"[확인] 첫 보고서: 서식(채무증권 펀드)의 채무증권 명세 → 조서 '신탁명세부정리' 지분증권 {len(rows)}종목 표로 다시 짬(천원) - "
                           "구분 이름(비상장주식 등)·보유수량(조서 이 시트에 없음, 비움)·주석 번호·문장 확인")

    def sibling_borrow_notes(self):
        ""
        if "_WP" not in self.pool.wb.sheetnames:
            return False
        WANT = (("좌당순이익", re.compile(r"좌\s*당\s*순\s*(이익|손익)")),)
        mine = self._note_heads(self.root)
        if not mine:
            self.issues.append("[진단] 주석 빌림 안 함: 서식 주석 머리 0개")
            return False
        par = {c: p for p in self.root.iter() for c in p}
        done = 0
        why = {}
        for nm_, rx in WANT:
            if any(rx.search(t) for _, _, t in mine):
                self.issues.append(f"[진단] 주석 빌림 안 함({nm_}): 서식에 이미 있음")
                continue
            if not any(rx.search(re.sub(r"\s", "", str(p_["label"]))) or re.search(r"가중평균.*좌수", str(p_["label"])) for p_ in self.pool.pairs):
                self.issues.append(f"[진단] 주석 빌림 안 함({nm_}): 조서에 그 줄 없음")
                continue
            for dpath in self.donors:
                try:
                    _, droot = load_dsd(dpath)
                except Exception:
                    why["읽기실패"] = why.get("읽기실패", 0) + 1
                    continue
                dh = self._note_heads(droot)
                k = next((i for i, (_, _, t) in enumerate(dh) if rx.search(t)), None)
                if k is None or k + 1 >= len(dh):
                    why["후보에 마디 없음"] = why.get("후보에 마디 없음", 0) + 1
                    continue
                nxt_title = re.sub(r"\s", "", dh[k + 1][2])
                at = next(((e, n) for e, n, t in mine if re.sub(r"\s", "", t) == nxt_title), None)
                if at is None:
                    why["다음 머리 불일치"] = why.get("다음 머리 불일치", 0) + 1
                    continue
                dpar = {c: p for p in droot.iter() for c in p}
                h0, h1 = dh[k][0], dh[k + 1][0]
                sp = dpar.get(h0)
                if sp is None or dpar.get(h1) is not sp:
                    why["부모 다름"] = why.get("부모 다름", 0) + 1
                    continue
                kids = list(sp)
                seg = kids[kids.index(h0):kids.index(h1)]
                t1 = h1.text or ""
                m1 = re.search(r"(&cr;)*\s*\d{1,2}\.\s*[가-힣][^&]*$", t1)
                if m1 and m1.start() > 0 and len(h1) == 0:
                    tail_p = copy.deepcopy(h1)
                    tail_p.text = t1[:m1.start()]
                    seg = seg + [tail_p]
                tpar = par.get(at[0])
                if tpar is None:
                    continue
                newnum = at[1]
                pos = list(tpar).index(at[0])
                after = False
                for e, n, t in mine:
                    if e is at[0]:
                        after = True
                    if after:
                        for sub in e.iter():
                            for a_ in ("text", "tail"):
                                v = getattr(sub, a_)
                                if v and self.HEAD_RX.search(v):
                                    setattr(sub, a_, self.HEAD_RX.sub(lambda m: m.group(1) + m.group(2) + str(int(m.group(3)) + 1) + m.group(4) + m.group(5), v, count=1))
                                    break
                            else:
                                continue
                            break
                cl = [copy.deepcopy(x) for x in seg]
                for sub in cl[0].iter():
                    hit = False
                    for a_ in ("text", "tail"):
                        v = getattr(sub, a_)
                        if v and self.HEAD_RX.search(v):
                            setattr(sub, a_, self.HEAD_RX.sub(lambda m: m.group(1) + m.group(2) + str(newnum) + m.group(4) + m.group(5), v, count=1))
                            hit = True
                            break
                    if hit:
                        break
                for x in cl:
                    for c in x.iter():
                        if c.tag in ("TD", "TE") and parse_num(text(c)) is not None and text(c).strip() not in ("",):
                            set_cell(c, "")
                miss = self._fill_borrowed(cl)
                for j, x in enumerate(cl):
                    tpar.insert(pos + j, x)
                    if x.tag == "TABLE":
                        self.frozen.add(id(x))
                    for t_ in x.iter("TABLE"):
                        self.frozen.add(id(t_))
                if miss:
                    self.issues.append(f"[확인] 새 주석 {nm_}: 조서에 없어 빈칸 - {', '.join(miss[:4])}")
                self.issues.append(f"[확인] 새 주석: {newnum}. {nm_} - 서식에 없어 같은 종류 보고서({os.path.basename(dpath)[:30]}) 꼴을 빌림, 숫자는 이 법인 조서 이름 추적(못 찾은 칸 '-'), 뒤 주석 번호 +1 · 본문 '(주석 n)' 참조 번호 확인")
                done += 1
                mine = self._note_heads(self.root)
                par = {c: p for p in self.root.iter() for c in p}
                break
            else:
                self.issues.append(f"[진단] 주석 빌림 안 함({nm_}): 후보 {len(self.donors)}개 - " + (", ".join(f"{k} {v}" for k, v in why.items()) or "없음"))
        return bool(done)

    def sibling_fin_tables(self, tables):
        ""
        only_blank = not self.sibling
        for i, t in enumerate(tables):
            g = grid(t)
            if not g:
                continue
            head = re.sub(r"\s|&cr;", "", " ".join(text(c) for tr, row in g[:2] for c, a, b in row))
            unit = table_unit(tables, i)
            q = lambda v: (Decimal(v) / unit).quantize(Decimal(1), rounding="ROUND_HALF_UP")
            if re.search(r"금융(자산|부채)범주", head) and not only_blank:
                tot = None
                sums = {}
                for tr, row in g[2:]:
                    labs = [text(c) for c, a, b in row if parse_num(text(c)) is None and text(c).strip() and text(c).strip() != "-"]
                    nums = [(c, a) for c, a, b in row if c not in [x for x, _, _ in row[:len(labs)]]]
                    if re.search(r"합\s*계", " ".join(labs)):
                        tot = nums
                        continue
                    b = self._book(labs[-1]) if labs else None
                    if b is None or len(nums) < 2:
                        continue
                    vals = [q(b[0]), q(b[0]), q(b[1]), q(b[1])]
                    for j, (c, a) in enumerate(nums[:4]):
                        set_cell(c, fmt_num(vals[j]))
                        sums[j] = sums.get(j, 0) + vals[j]
                if tot and sums:
                    for j, (c, a) in enumerate(tot[:4]):
                        set_cell(c, fmt_num(sums.get(j, 0)))
            elif "대손설정률" in head:
                for tr, row in g[2:]:
                    labs = [text(c) for c, a, b in row if text(c).strip() and parse_num(text(c)) is None and "%" not in text(c) and "이내" not in text(c)]
                    b = self._book(labs[0]) if labs else None
                    if b is None:
                        continue
                    nums = [c for c, a, b_ in row[1:] if "%" not in text(c) and "이내" not in text(c)]
                    vals = [q(b[2]), q(b[0]), q(-b[4]), q(b[3]), q(b[1]), q(-b[5])]
                    for c, v in zip(nums[-6:], vals):
                        if only_blank and text(c).strip():
                            continue
                        set_cell(c, fmt_num(v))

    def _hold_blocks(self):
        ""
        wbs = [self.pool.wb]
        src_ = getattr(self, "src_a", None)
        if src_ and os.path.exists(src_):
            try:
                import convert_A as _ca
                wbs.append(openpyxl.load_workbook(_ca.as_xlsx(src_), data_only=True))
            except Exception:
                pass
        nz = lambda v: re.sub(r"\s", "", str(v or ""))
        for wb in wbs:
            for ws in wb.worksheets:
                R = [list(r) for r in ws.iter_rows(values_only=True)]
                out = []
                for k, r in enumerate(R):
                    hs = [nz(v) for v in r]
                    q = next((j for j, h in enumerate(hs) if "보유좌수" in h or h == "보유수량"), None)
                    c = next((j for j, h in enumerate(hs) if "취득시" in h or h in ("취득가액", "취득금액")), None)
                    b = next((j for j, h in enumerate(hs) if h.startswith("평가액") or h in ("장부가액", "장부금액")), None)
                    if None in (q, c, b) or k + 1 >= len(R):
                        continue
                    name = None
                    for rr in R[max(0, k - 4):k][::-1]:
                        ss = [v for v in rr if isinstance(v, str) and v.strip()]
                        if len(ss) == 1 and len([v for v in rr if v not in (None, "")]) == 1 and re.search(r"호|신탁|펀드|증권", ss[0]):
                            name = ss[0].strip()
                            break
                    v = R[k + 1]
                    vals = [v[j] if j < len(v) else None for j in (q, c, b)]
                    if name and all(isinstance(x, (int, float)) for x in vals) and vals[0] > 0:
                        out.append((name, vals[0], vals[1], vals[2]))
                if out:
                    return out, ws.title
        return [], None

    def _rebuild_holdings(self, t, i):
        ""
        hb, sn = self._hold_blocks()
        if len(hb) < 1:
            return False
        trs = list(t.iter("TR"))
        if len(trs) < 3:
            return False
        par = {c: p for p in self.root.iter() for c in p}
        p_ = par.get(t)
        if p_ is None:
            return False
        old = copy.deepcopy(t)
        unit = None
        kids = list(p_)
        k_ = kids.index(t)
        if k_ > 0 and kids[k_ - 1].tag == "TABLE" and re.search(r"단위", text(kids[k_ - 1])):
            unit = copy.deepcopy(kids[k_ - 1])
        body = [tr for tr in trs[1:] if cells(tr) and not re.search(r"^합\s*계", text(cells(tr)[0]))]
        tot = next((tr for tr in trs[1:] if cells(tr) and re.search(r"^합\s*계", text(cells(tr)[0]))), None)
        if not body:
            return False
        proto = body[0]
        for tr in body:
            par[tr].remove(tr)
        host = par[tot] if tot is not None else par[trs[0]]
        ins_at = list(host).index(tot) if tot is not None else None
        pc = cells(proto)
        sfx = [re.search(r"(좌|원|주)\s*$", text(c).strip()).group(1) if re.search(r"(좌|원|주)\s*$", text(c).strip()) else "" for c in pc]
        kind_ = text(pc[0]).strip()
        new_rows = []
        for nm, q, c, b in hb:
            tr = copy.deepcopy(proto)
            cs = cells(tr)
            vals = [kind_, nm, q, c, b] if len(cs) >= 5 else [nm, q, c, b]
            for j, v in enumerate(vals[:len(cs)]):
                set_cell(cs[j], v if isinstance(v, str) else fmt_num(v) + sfx[j])
            new_rows.append(tr)
        pos = ins_at if ins_at is not None else len(list(host))
        for k2, tr in enumerate(new_rows):
            host.insert(pos + k2, tr)
        if tot is not None:
            tc = cells(tot)
            sums = [sum(x[1] for x in hb), sum(x[2] for x in hb), sum(x[3] for x in hb)]
            for j, v in zip(range(len(tc) - 3, len(tc)), sums):
                set_cell(tc[j], fmt_num(v) + sfx[j] if j < len(sfx) else fmt_num(v))

        kids = list(p_)
        k_ = kids.index(t)
        at = k_ + 1
        if at < len(kids) and kids[at].tag == "P" and re.search(r"평가액|\(주", text(kids[at])):
            at += 1
        mk = copy.deepcopy(kids[k_ - 2]) if k_ >= 2 and kids[k_ - 2].tag == "P" else None
        add = []
        if os.environ.get("SPC_HOLD_PRIOR_TABLE", "1") != "0":
            pm = ET.Element("P")
            if pm is not None:
                pm.text = "<전기말>"
                add.append(pm)
            if unit is not None:
                add.append(unit)
            add.append(old)
            for k2, e in enumerate(add):
                p_.insert(at + k2, e)
        self.issues.append(f"[정리] 표{i + 1} 보유 명세: 직전 숫자 그대로라 조서 '{sn}' 블록 {len(hb)}개(보유좌수·취득시 평가·평가액)로 당기 표를 다시 짜고 원래 표는 '<전기말>' 표로 뒤에 둠 - (주1) 평가액 문장·종목 이름 확인")
        self.issues.append(f"[확인] 표{i + 1} 보유 명세를 조서로 다시 짬(종목 {len(hb)}개) - '(주1)' 문단 금액은 이전 값일 수 있음")
        return True

    def stale_holdings(self, tables):
        ""
        if self.sibling or os.environ.get("SPC_STALE_HOLD", "1") == "0" or not getattr(self, "prior_path", None):
            return
        HEAD = lambda t: re.sub(r"\s|&cr;", "", " ".join(text(c) for tr in list(t.iter("TR"))[:2] for c in cells(tr)))
        nums = lambda t: sorted(v for v in (parse_num(re.sub(r"\s*(좌|원|주|천원)\s*$", "", text(c).strip())) for tr in t.iter("TR") for c in cells(tr)) if v is not None and abs(v) >= 1)
        try:
            base = [nums(t) for t in load_dsd(self.prior_path)[1].iter("TABLE")]
        except Exception:
            return
        for i, t in enumerate(tables):
            h = HEAD(t)
            if not (re.search(r"보유(수량|좌수|주식수)|주식수|좌수", h) and "장부" in h):
                continue
            n = nums(t)
            if len(n) >= 4 and n in base:
                if os.environ.get("SPC_HOLD_REBUILD", "1") != "0" and self._rebuild_holdings(t, i):
                    continue
                self.issues.append(f"[확인] 표{i + 1} 보유 명세: 숫자가 직전 보고서 표와 똑같음 - 이번 결산 신탁부 명세(보유좌수·취득가액·장부가액)로 바꿨는지 확인"
                                   " (직전이 한 기간 표면 정답 관행은 '<당기말>'·'<전기말>' 두 표)")

    def sibling_finish(self, tables):
        ""
        if not self.sibling:
            return
        self.fix_equity_dates(tables)
        self._sibling_eq_scrub(tables)
        self._sibling_dash(tables)

    def _sibling_eq_scrub(self, tables):
        ""
        if os.environ.get("SPC_SIB_EQ_SCRUB", "1") == "0":
            return
        eqs = [x for x in tables if grid(x) and self._is_equity(grid(x))]
        keep = getattr(self, "_eq_tab", None)
        if keep is not None and os.environ.get("SPC_SIB_EQ_EXTRA", "1") != "0":
            gone = 0
            for x in eqs:
                if id(x) == keep:
                    continue
                p_ = next((q for q in self.root.iter() if x in list(q)), None)
                if p_ is not None:
                    p_.remove(x)
                    gone += 1
            if gone:
                self.issues.append(f"[확인] 첫 보고서 자본변동표: 조서로 다시 짠 표 말고 서식에 남은 자본변동표 표 {gone}개를 뺌(서식 SPC 숫자) - 앞뒤 제목·'(단위' 줄 확인")
            return
        t = eqs[0] if eqs else None
        if t is None or id(t) in getattr(self, "built", set()) or getattr(self, "_eq_wp", False):
            return
        ours = set()
        for ws in self.pool.wb.worksheets:
            for r in ws.iter_rows(values_only=True):
                for v in r:
                    if isinstance(v, (int, float)) and not isinstance(v, bool) and abs(v) >= 1:
                        ours.add(abs(round(v)))
        n = 0
        for tr in t.iter("TR"):
            for c in cells(tr)[1:]:
                v = parse_num(text(c))
                if v is not None and abs(v) >= 1 and abs(round(v)) not in ours:
                    set_cell(c, "")
                    n += 1
        if n:
            self.issues.append(f"[확인] 첫 보고서 자본변동표: 조서 자변으로 다시 짜지 못해 서식 SPC 숫자 {n}칸을 비움(이 SPC 조서·A에 없는 숫자) - 자변 명세로 입력")

    def fix_equity_dates(self, tables=None):
        ""
        info = self.pool.info
        for t in (tables if tables is not None else list(self.root.iter("TABLE"))):
            for tr in t.iter("TR"):
                cs = cells(tr)
                if not cs:
                    continue
                c0 = text(cs[0])
                m = re.search(r"\d{4}\s*[.\-]\s*\d{1,2}\s*[.\-]\s*\d{1,2}(?=\s*\((전기초|전기말|당기초|당기말)\))", c0)
                if m and info.get(m.group(1)):
                    d = info[m.group(1)]
                    if c0[m.start():m.end()] != f"{d:%Y.%m.%d}":
                        set_cell(cs[0], c0[:m.start()] + f"{d:%Y.%m.%d}" + c0[m.end():])

    def _sibling_dash(self, tables):
        for i, t in enumerate(tables):
            g = grid(t)
            if not g or self._is_equity(g):
                continue
            pc = period_columns(g)
            if not pc:
                continue
            for tr, row in g[1:]:
                lab = row_label(row, 1).strip()
                if not re.match(r"^(\d+|[가-하])\.", lab):
                    continue
                if not any(parse_num(text(c)) is not None for c, a, b in row[1:]):
                    continue
                for c, a, b in row[1:]:
                    if c.tag != "TH" and not text(c).strip() and any(x <= a <= y for x, y in pc) \
                            and not any(parse_num(text(c2)) is not None for c2, a2, b2 in row[1:] if a2 != a and any(x <= a2 <= y for x, y in pc) and (pc[0][0] <= a <= pc[0][1]) == (pc[0][0] <= a2 <= pc[0][1])):
                        set_cell(c, "-")

    def sibling_cf_gross(self, tables):
        ""
        if not self.sibling:
            return
        t = next((x for x in tables if self.kind.get(id(x)) == "CF"), None)
        g = grid(t) if t is not None else None
        if not g:
            return
        rows_ = [(re.sub(r"\s+", "", row_label(row, 1)), row) for tr, row in g[1:]]
        pc = period_columns(g)
        if not pc:
            return
        ca, cb = pc[0]
        def cur(row):
            cs = [c for c, a, b in row[1:] if ca <= a <= cb and parse_num(text(c)) is not None]
            return (cs[0], parse_num(text(cs[0]))) if cs else (None, None)
        pick = lambda pat: next((row for lab, row in rows_ if re.search(pat, lab)), None)
        acq, intr = pick(r"유동화대출채권의?(취득|양수)"), pick(r"유동화(대출채권|자산)이자수익")
        tin, tout = pick(r"^1\.영업활동으로인한현금유입액"), pick(r"^2\.영업활동으로인한현금유출액")
        net = getattr(self, "_cf_net", {})
        A = [(re.sub(r"\s+", "", str(p["label"])), p["cur"]) for p in self.pool.pairs if p["sheet"] == "CF" and p.get("col", 0) == 0]
        def reset(row, pat):
            c, v = cur(row) if row is not None else (None, None)
            a = next((x for l, x in A if re.search(pat, l)), None)
            if c is not None and a is not None:
                set_cell(c, fmt_num(a))
        if net and tin and tout:
            reset(tin, r"^1\.영업활동으로인한현금유입액"); reset(tout, r"^2\.영업활동으로인한현금유출액")
            for pat in (r"^[가-하]\.이자수익$", r"^[가-하]\.수수료수익$", r"^[가-하]\.수수료비용$"):
                reset(pick(pat), pat)
            moves = [(pick(r"^[가-하]\.이자수익"), net.get((False, "법인세의납부"), 0), tin),
                     (pick(r"^[가-하]\.수수료수익"), net.get((False, "기타"), 0), tin),
                     (pick(r"^[가-하]\.수수료비용"), net.get((True, "기타"), 0), tout)]
            done = []
            for row, amt, tot in moves:
                c, v = cur(row) if row else (None, None)
                if c is None or not amt or v is None or abs(v) < amt:
                    continue
                set_cell(c, fmt_num(abs(v) - amt))
                for tot_ in (tin, tout):
                    ct, vt = cur(tot_)
                    if ct is not None:
                        set_cell(ct, fmt_num(abs(vt) - amt))
                done.append(re.sub(r'^[가-하]\.', '', row_label(row, 1)).strip() + f" −{amt:,.0f}")
            if done:
                self.issues.append("[확인] 현금흐름표 상계: " + ", ".join(done) + " (A '기타'·'법인세의 납부' 줄을 관련 줄과 상계 - 작성자 관행 확인)")
        bs = [p for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0 and re.sub(r"\s+", "", p["label"]) in ("유동화대출채권", "1.유동화대출채권")]
        if not (acq and intr and tin and tout and bs):
            return
        face = (bs[0]["cur"] or 0) - (bs[0]["prev"] or 0)
        c0, v0 = cur(acq)
        if c0 is None or not v0 or face <= v0:
            return
        gap = face - abs(v0)
        if gap > abs(face) * Decimal("0.01"):
            return
        for row in (acq, intr, tin, tout):
            c, v = cur(row)
            if c is not None:
                set_cell(c, fmt_num((abs(v) + gap) * (1 if v >= 0 else -1)))
        self.issues.append(f"[확인] 현금흐름표: 대출채권 양수 경과이자 {gap:,.0f}원을 총액 표시(취득 = 액면, 이자수익에 더함) - 작성자 관행 확인")

    def sibling_cf_subtotals(self, tables):
        ""
        if not self.sibling:
            return
        for ti, t in enumerate(tables):
            g = grid(t)
            if not g or not any("영업활동에서 창출된 현금" in re.sub(r"\s+", " ", row_label(row, 1)) for tr, row in g):
                continue
            pcs = period_columns(g)
            unit = table_unit(tables, ti)
            if pcs:
                for tr, row in g[1:]:
                    lab = row_label(row, 1).strip()
                    if not re.match(r"^[가-하]\.", lab):
                        continue
                    cc = [c for c, a, b in row[1:] if pcs[0][0] <= a <= pcs[0][1]]
                    if cc and re.search(r"사채의?\s*증가\s*\(\s*감소\s*\)", lab):
                        nv = self._indirect_line(lab, unit)
                        if nv is not None:
                            set_cell(cc[0], fmt_num(nv))
                        continue
                    if cc and re.search(r"사채할인발행차금\s*상각", lab):
                        par = next((x for x in t.iter() if tr in list(x)), None)
                        if par is not None:
                            par.remove(tr)
                        continue
                    if cc and not text(cc[0]).strip():
                        nv, why = self.label_trace(lab, unit, ("CF",), pcs[0][0])
                        if nv is None:
                            nv = self._indirect_line(lab, unit)
                        if nv is not None:
                            set_cell(cc[0], fmt_num(nv))
            g = grid(t)
            cols = sorted({a for tr, row in g[1:] for c, a, b in row[1:]})
            num = lambda row, a: next((parse_num(text(c)) for c, a2, b in row[1:] if a2 == a), None)
            cell = lambda row, a: next((c for c, a2, b in row[1:] if a2 == a), None)
            rows_ = [(row_label(row, 1).strip(), row) for tr, row in g[1:]]
            n = 0
            for a in cols:
                tops = []
                for k, (lab, row) in enumerate(rows_):
                    if re.match(r"^\d+\.", lab) and "창출된 현금" not in lab:
                        subs = []
                        for lab2, row2 in rows_[k + 1:]:
                            if re.match(r"^\d+\.", lab2):
                                break
                            if re.match(r"^[가-하]\.", lab2):
                                subs.append(num(row2, a) or 0)
                        c = cell(row, a)
                        v = num(row, a)
                        if subs and c is not None and not text(c).strip():
                            v = sum(subs)
                            set_cell(c, fmt_num(v))
                            n += 1
                        tops.append(v or 0)
                    elif "창출된 현금" in lab:
                        c = cell(row, a)
                        if c is not None and not text(c).strip() and tops:
                            set_cell(c, fmt_num(sum(tops)))
                            n += 1
            if n:
                self.issues.append(f"[셋팅] 표{ti} 현금흐름 소계 {n}칸: 아래 항목 합으로 채움")

    def sibling_loan_tables(self, tables):
        ""
        if not self.sibling:
            return
        loans = []
        try:
            import contract_parse
            if getattr(self, "spc_dir", None):
                loans = contract_parse.loan_terms(self.spc_dir)
        except Exception:
            loans = []
        L = loans[0] if loans else {}
        for ti, t in enumerate(tables):
            trs = list(t.iter("TR"))
            if not trs or "차주" not in text(trs[0]):
                continue
            unit = table_unit(tables, ti)
            bs = lambda code: sum(self.pool.cur_of(p, unit) for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0 and p.get("code") == code)
            loan, allow = bs(120), bs(122) + bs(139)
            head = [re.sub(r"\s", "", text(c)) for c in cells(trs[0])]
            g = grid(t)
            pcs = period_columns(g)
            prior = pcs[1] if pcs and len(pcs) > 1 else None
            for (tr, row) in g[1:]:
                cs = [c for c, a, b in row]
                if not cs:
                    continue
                lab = re.sub(r"\s", "", text(cs[0]))
                if all(re.fullmatch(r"(당기말?|전기말?|당기|전기)?", re.sub(r"\s", "", text(c))) for c in cs):
                    continue
                for k, (c, a, b) in enumerate(row[1:], 1):
                    hh = [re.sub(r"\s", "", text(x)) for x, a2, b2 in g[0][1] if a2 <= a <= b2]
                    h = hh[0] if hh else (head[k] if k < len(head) else "")
                    v = text(c).strip()
                    if prior and prior[0] <= a <= prior[1] and ("장부" in h or "금액" in h or parse_num(v) is not None):
                        if v not in ("", "-") or not v:
                            set_cell(c, "-")
                        continue
                    if ("대손" in lab or "합계" in lab) and "이자율" in h:
                        set_cell(c, "")
                        continue
                    if "차주" in h or "실행일" in h:
                        if v:
                            set_cell(c, "")
                    elif "만기" in h:
                        set_cell(c, L.get("만기일") or "")
                    elif "이자율" in h:
                        set_cell(c, f"{L['이율'] * 100:.2f}%" if L.get("이율") else "")
                    elif parse_num(v) is not None or v in ("",):
                        if "대손" in lab:
                            set_cell(c, fmt_num(allow) if allow else "-")
                        elif "합계" in lab or "합" == lab[:1]:
                            set_cell(c, fmt_num(loan + allow if allow < 0 else loan - abs(allow)))
                        elif loan:
                            set_cell(c, fmt_num(loan))
            self.issues.append(f"[확인] 표{ti} 대출채권 명세: 금액은 A, 이율·만기는 대출약정서{'(' + L.get('파일', '')[:20] + ')' if L else '(못 읽음)'}, 차주명·실행일은 입력 필요(서식 SPC 값 지움)")

    def deficit_rows(self, tables):
        ""
        if not self.sibling:
            return
        t = self._statement_table(tables, "BS")
        if t is None:
            return
        g = grid(t)
        pc = period_columns(g)
        if not pc:
            return
        unit = table_unit(tables, tables.index(t))
        re_ = [p for p in self.pool.pairs if p["sheet"] == "BS" and p.get("code") in (421, 422, 423) and p.get("col", 0) == 0]
        cur = sum(self.pool.cur_of(p, unit) for p in re_ if p.get("code") == 421)
        prev = sum((p["prev"] / 1000 if unit != 1 and is_won(p) else p["prev"]) for p in re_ if p.get("code") == 421)
        for tr, row in g[1:]:
            lab = row_label(row, 1)
            if "결손금" not in lab or "이익잉여금" in lab:
                continue
            for c, a, b in row[1:]:
                v = cur if pc[0][0] <= a <= pc[0][1] else prev if pc[1][0] <= a <= pc[1][1] else None
                if v is not None and v < 0 and (parse_num(text(c)) in (None, 0)) and text(c).strip() in ("", "-"):
                    if set_cell(c, fmt_num(-v)):
                        self.issues.append(f"[셋팅] BS '{lab.strip()[:20]}' {'당기' if pc[0][0] <= a <= pc[0][1] else '전기'} {fmt_num(-v)}: A 이익잉여금 음수 → 결손금")

    def sibling_names(self, tables):
        ""
        if not self.sibling:
            return
        for sh in ("BS", "IS"):
            try:
                t = self._statement_table(tables, sh)
            except Exception:
                t = None
            if t is None or id(t) in self.frozen:
                continue
            ti = tables.index(t)
            unit = table_unit(tables, ti)
            pc = period_columns(grid(t))
            if not pc:
                continue
            sec = None
            for tr, row in grid(t)[1:]:
                label = row_label(row, 1)
                lk = re.sub(r"\s", "", label)
                if sh == "BS" and re.match(r"^\[?(자산|부채|자본)\]?$", lk):
                    sec = lk.strip("[]")
                    continue
                if sh == "BS" and "현금및현금성자산" in lk:
                    cash = sum(self.pool.cur_of(p, unit) for p in self.pool.pairs if p["sheet"] == "BS" and p.get("col", 0) == 0 and p.get("code") in range(101, 112))
                    for c, a, b in row[1:]:
                        if pc[0][0] <= a <= pc[0][1] and not text(c).strip() and cash:
                            set_cell(c, fmt_num(cash))
                            self.issues.append(f"[셋팅] BS 현금및현금성자산 {fmt_num(cash)}: A 현금성 계정 합")
                            break
                    continue
                if not label.strip() or GENERIC.match(label.strip()) or re.search(r"총\s*계|합\s*계", label) \
                        or re.match(r"^\s*[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.", label):
                    continue
                vals = [parse_num(text(c)) for c, a, b in row[1:] if pc[0][0] <= a <= pc[0][1] and parse_num(text(c))]
                if not vals:
                    continue
                v = vals[0]
                rng = {"자산": range(100, 200), "부채": range(200, 400), "자본": range(400, 500)}.get(sec)
                hits = [p for p in self.pool.pairs if p["sheet"] == sh and p.get("col", 0) == 0 and p["cur"]
                        and abs(self.pool.cur_of(p, unit) - v) < 1 and (rng is None or (p.get("code") or 0) in rng)]
                names = {norm_label(p["label"]) for p in hits}
                if len(names) != 1 or norm_label(label) in names:
                    continue
                newname = re.sub(r"^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.|\d+\.)\s*", "", str(hits[0]["label"])).strip()
                c0 = row[0][0]
                m_ = re.match(r"^(\s*(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.|\d+\.)?\s*)(.*?)(\s*\(주석[^)]*\))?\s*$", text(c0))
                if m_ and newname and norm_label(m_.group(2)) != norm_label(newname) and set_cell(c0, f"{m_.group(1)}{newname}{m_.group(3) or ''}"):
                    self.issues.append(f"[셋팅] {sh} 계정 이름 '{m_.group(2).strip()}' → A '{newname}'(서식 SPC 이름 바꿈)")

    def roll_prior_tables(self, tables):
        ""
        if self.annual is not None or self.sibling or os.environ.get("SPC_ROLL_PRIOR_TABLE", "1") == "0":
            return
        try:
            _, old = load_dsd(self.prior_path)
        except Exception:
            return
        lab = lambda tr: re.sub(r"\s", "", text(cells(tr)[0])) if cells(tr) else ""
        olds = [list(t.iter("TR")) for t in old.iter("TABLE")]
        for ti, t in enumerate(tables):
            trs = list(t.iter("TR"))
            ls = [lab(tr) for tr in trs]
            if not (any(l.startswith("전기초") for l in ls) and any(l.startswith("전기말") for l in ls)):
                continue
            want = [l.replace("전기", "당기", 1) if l.startswith("전기") else l for l in ls]
            head = [text(c) for c in cells(trs[0])]
            for o in olds:
                if len(o) == len(trs) and [lab(tr) for tr in o] == want and [text(c) for c in cells(o[0])] == head:
                    n = 0
                    for tr, otr in zip(trs[1:], o[1:]):
                        cs, ocs = cells(tr), cells(otr)
                        if len(cs) != len(ocs):
                            break
                        for c, oc in list(zip(cs, ocs))[1:]:
                            v = text(oc)
                            if parse_num(v) is not None or v.strip() == "-":
                                if text(c) != v and set_cell(c, v):
                                    n += 1
                    if n:
                        self.issues.append(f"표{ti} 전기 증감표: 기준 보고서 당기 증감표 그대로 옮김({n}칸)")
                    break

    def _interim_prepare(self, tables):
        ""
        AT = list(self.annual.iter("TABLE"))
        AG = [grid(t) if "---" not in text(t) else [] for t in AT]
        apar = {c: p for p in self.annual.iter() for c in p}
        bpar = {c: p for p in self.root.iter() for c in p}
        alead = [lead_text(apar, t) for t in AT]
        AL = [label_set(g) for g in AG]
        akind = {}
        for sh in ("BS", "IS", "CF"):
            for t in self._statement_tables(AT, sh):
                akind.setdefault(id(t), sh)
        start = min((k for k, t in enumerate(tables) if id(t) in self.kind), default=0)
        used = set()
        for i, t in enumerate(tables):
            if i < start or "---" in text(t):
                continue
            g = grid(t)
            if not g or self._is_equity(g):
                continue
            ls = label_set(g)
            if not ls:
                continue
            k = self.kind.get(id(t))
            lead = lead_text(bpar, t)
            if (k is None and not period_columns(g) and not getattr(self, "samefy", False)
                    and os.environ.get("SPC_NOTE_EXPAND_PREV", "1") != "0"):

                h0 = [c for tr, row in g[:1] for c, a, b in row]
                if (len(h0) == 2 and re.fullmatch(r"\s*(구\s*분|과\s*목)\s*", text(h0[0]))
                        and re.fullmatch(r"\s*당\s*(분|반)\s*기\s*", text(h0[1]))
                        and not re.search(r"<", lead or "")):
                    pk = re.sub(r"\s", "", text(h0[1]))[1]
                    for tr_, row_ in g:
                        last = row_[-1][0]
                        par_ = self._parent(t, last)
                        if par_ is None:
                            continue
                        nc_ = copy.deepcopy(last)
                        if tr_ is g[0][0]:
                            set_cell(nc_, f"전{pk}기")
                        par_.insert(list(par_).index(last) + 1, nc_)
                    self.issues.append(f"[반기] 표{i}: 기준 표가 당{pk}기 한 열 - 전{pk}기 열(= 기준 당{pk}기) 붙임 - 확인")
                    g = grid(t)
            prior_ver = bool(PRIOR_LEAD.search(lead))
            if k == "BS" and os.environ.get("SPC_INT_BS_FROM_A") == "1":
                self.pit_a.add(id(t))
                self.issues.append(f"[반기] 표{i}: 재무상태표 - 당기·전기말 값을 A 당기·전기 열에서 채움(6개월 사업연도)")
                continue
            best = (0, None)
            for j, (ta, ga, la) in enumerate(zip(AT, AG, AL)):
                if (j in used and not prior_ver) or not la or self._is_equity(ga):
                    continue
                if prior_ver and not CUR_LEAD.search(alead[j]):
                    continue
                if period_columns(g) and not annual_pc(ga)[0]:
                    continue
                if k or akind.get(id(ta)):
                    if akind.get(id(ta)) != k:
                        continue
                s = len(ls & la) / len(ls | la)
                hb = [norm_label(text(c)) for c, a, b in g[first_body_row(g) - 1][1]] if first_body_row(g) else []
                ha = [norm_label(text(c)) for c, a, b in ga[first_body_row(ga) - 1][1]] if first_body_row(ga) else []
                s += 0.2 * (len(hb) == len(ha)) - 0.002 * abs(j - i)
                if s > best[0]:
                    best = (s, j)
            if best[0] < (0.2 if prior_ver else 0.4):
                pc0 = period_columns(g)
                if pc0 and not prior_ver:
                    h0 = " ".join(text(c) for tr, row in g[:3] for c, a, b in row if a == pc0[0][0] and CUR.search(text(c)))
                    if PIT.search(h0) or (k == "BS" and os.environ.get("SPC_INT_BS_PIT", "1") != "0"):
                        self.pit_a.add(id(t))
                        self.issues.append(f"[반기] 표{i}: 연차 짝 없음 - 전기말 값을 A 전기 열에서 채움")
                        if os.environ.get("SPC_PIT_HDR_PAIR", "1") != "0":
                            hn_ = lambda gg: tuple(re.sub(r"당\s*(반|분)?\s*기\s*말|당\s*기\s*말", "당기말", norm_label(text(c))) for c, a, b in (gg[0][1] if gg else []))
                            hb_ = hn_(g)
                            ga_ = next((ga for ga in AG if ga and len(hb_) >= 3 and (hn_(ga) == hb_ or (set(hb_) <= set(hn_(ga)) and len(hn_(ga)) - len(hb_) <= 1))), None)
                            if ga_ is not None:
                                self.prev_ann[id(t)] = ga_
                                self.issues.append(f"[반기] 표{i}: 머리 줄 같은 연차 표로 전기말 열 채움(줄 이름으로) - 확인")
                                if os.environ.get("SPC_PIT_LABEL_FROM_ANN", "1") != "0":
                                    self._labels_from_annual(i, g, ga_, len(ga_[0][1]) - len(g[0][1]))
                continue
            j = best[1]
            if not prior_ver:
                used.add(j)
            ga = AG[j]
            pc = period_columns(g)
            if prior_ver:
                pit = True
                self.frozen.add(id(t))
            elif pc:
                (ca, cb), _ = pc
                hdr = " ".join(text(c) for tr, row in g[:3] for c, a, b in row if a == ca and CUR.search(text(c)))
                hdr_all = " ".join(text(c) for tr, row in g[:3] for c, a, b in row)
                prev_fy = os.environ.get("SPC_PREV_FY_PIT", "1") != "0" and re.search(r"당\s*(반|분)\s*기", hdr_all) and re.search(r"전\s*기(?!\s*(말|초))", hdr_all) \
                    and not re.search(r"전\s*(반|분)\s*기", hdr_all)

                pit = bool(PIT.search(hdr)) or (k == "BS" and os.environ.get("SPC_INT_BS_PIT2", "1") != "0")
                if prev_fy and not pit:
                    self.prev_ann[id(t)] = ga
            else:
                pit = not any(re.search(r"\d{4}\.\d{2}\.\d{2}\s*~", row_label(row, 1)) for tr, row in g)
            self.issues.append(f"[반기] 표{i} ← 연차 표{j} ({'전기말 그대로' if prior_ver else '시점형' if pit else '기간형'}, 유사도 {best[0]:.2f})")
            if not pit:
                self.amap[id(t)] = ga
                continue
            wb = max(b for tr, row in g for c, a, b in row)
            wa = max(b for tr, row in ga for c, a, b in row)
            if (wa > wb and not pc and period_columns(ga) and not prior_ver and k is None
                    and os.environ.get("SPC_INT_RESHAPE", "1") != "0"):

                src_t = AT[j]
                cur_lab = next((text(c).strip() for tr, row in g[:3] for c, a, b in row if CUR.search(text(c))), "")
                for ch in list(t):
                    t.remove(ch)
                t.attrib.clear()
                t.attrib.update(src_t.attrib)
                t.text = src_t.text
                for ch in src_t:
                    t.append(copy.deepcopy(ch))
                if cur_lab:
                    for tr in list(t.iter("TR"))[:3]:
                        for c in cells(tr):
                            tx = text(c)
                            if CUR.search(tx) and not PRE.search(tx) and tx.strip() != cur_lab:
                                set_cell(c, cur_lab)
                self.issues.append(f"[반기] 표{i}: 기준 표는 당기 한 묶음, 연차 표{j}는 당기·전기 두 묶음 → 연차 모양으로 바꿈(전기말 = 연차 당기, 당기 = A) - 확인")
                continue
            if wb != wa or annual_pc(ga)[1]:
                self.amap[id(t)] = ga
                self.pit_key.add(id(t))
                continue
            fb, fa = first_body_row(g), first_body_row(ga)
            parent = self._parent(t, g[fb][0]) if fb < len(g) else None
            if parent is None:
                continue
            olds = [tr for tr, row in g[fb:]]
            seen = {}
            base_lab = {}
            for tr, row in g[fb:]:
                n = norm_label(row_label(row, 1))
                base_lab.setdefault(n, []).append(tr)
            pos = list(parent).index(olds[0])
            for tr in olds:
                parent.remove(tr)
            border = {}
            for q, (tr, row) in enumerate(g[fb:]):
                border.setdefault(norm_label(row_label(row, 1)), q)
            arows, last = [], -1.0
            for q, (tr, row) in enumerate(ga[fa:]):
                n = norm_label(row_label(row, 1))
                o = border.get(n)
                last = o if o is not None else last + 0.001
                arows.append((last, q, tr, row))
            arows.sort(key=lambda x: (x[0], x[1]))
            for q, (_, _, tr, row) in enumerate(arows):
                nt = copy.deepcopy(tr)
                n = norm_label(row_label(row, 1))
                m = seen.get(n, 0)
                seen[n] = m + 1
                src = base_lab.get(n, [])
                if m < len(src):
                    bc, nc = cells(src[m]), cells(nt)
                    if bc and nc and parse_num(text(bc[0])) is None:
                        ann_lab = text(nc[0])
                        nt[list(nt).index(nc[0])] = copy.deepcopy(bc[0])
                        if os.environ.get("SPC_INT_KEEP_NUM", "1") != "0":
                            rx_ = r"^\s*((?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+|IX|IV|V?I{1,3}|V|X)\.)"
                            ma_, mb_ = re.match(rx_, ann_lab), re.match(rx_, text(bc[0]))
                            if ma_ and mb_ and ma_.group(1) != mb_.group(1):
                                c_new = cells(nt)[0]
                                set_cell(c_new, re.sub(rx_, lambda m_: m_.group(0).replace(mb_.group(1), ma_.group(1)), text(c_new), count=1))
                parent.insert(pos + q, nt)
            self.stats["interim_pit"] = self.stats.get("interim_pit", 0) + 1

    def _expand_first_period(self, tables, only=None):
        ""
        if only is None and any(period_columns(grid(t)) and not re.search(r"감사참여|인원수|투입시간", text(t)) for t in tables):
            return False
        g0 = self.pool.info
        if not all(k in g0 for k in ("전기 기수", "전기초", "전기말", "당기말")):
            return False
        pn = g0["전기 기수"]
        try:
            if os.environ.get("SPC_NO_EXPAND_P0", "0") != "0" and int(pn) <= 0:
                return False
        except (TypeError, ValueError):
            pass
        k = lambda d: f"{d.year:04d}년 {d.month:02d}월 {d.day:02d}일"
        ce = g0["당기말"]
        pe_half = dt.date(ce.year - 1, ce.month, min(ce.day, 28 if ce.month == 2 else ce.day))
        par = {c: p for p in self.root.iter() for c in p}
        n_tab = n_cov = n_ttl = 0
        for t in tables:
            if only is not None and id(t) not in only:
                continue
            g = grid(t)
            if not g or "---" in text(t):
                continue
            tt = re.sub(r"\s+", " ", text(t))

            if len(g) <= 4 and re.search(r"제\s*\d+\s*기", tt) and "부터" in tt and "까지" in tt and not CUR.search(tt):
                cp = copy.deepcopy(t)
                cp.attrib["_keep"] = "1"
                for e in cp.iter():
                    for a in ("AUNIT", "AUNITVALUE"):
                        e.attrib.pop(a, None)
                    if e.tag == "TU":
                        e.tag = "TD"
                p = par[t]
                p.insert(list(p).index(t) + 1, cp)
                n_cov += 1
                continue

            if len(g) <= 3 and re.search(r"제\s*\d+\s*\(?당?\)?\s*기", tt) and re.search(r"현재|까지", tt) and len(tt) < 120:
                tr = next((tr for tr, row in g if re.search(r"제\s*\d+", text(tr))), None)
                if tr is None:
                    continue
                cp = copy.deepcopy(tr)
                cp.attrib["_keep"] = "1"
                cell = next((c for c in cells(cp) if re.search(r"제\s*\d+", text(c))), None)
                if cell is None or not set_cell(cell, ""):
                    continue
                if "현재" in tt:
                    set_cell(cell, f"제 {pn}(전)기 {k(g0['전기말'])} 현재")
                else:
                    half = "반기 " if "반기" in tt else ("분기 " if "분기" in tt else "")
                    set_cell(cell, f"제 {pn}(전)기 {half}{k(g0['전기초'])}부터 {k(pe_half if half else g0['전기말'])}까지")
                pp = par[tr]
                pp.insert(list(pp).index(tr) + 1, cp)
                n_ttl += 1
                continue

            hdr = next(((r, c, a, b) for r, (tr, row) in enumerate(g[:3]) for c, a, b in row
                        if CUR.search(text(c)) and not PRE.search(text(c))), None)
            if self._is_equity(g):
                heads = [k2 for k2, (tr, row) in enumerate(g) if EQ_HEAD.match(row_label(row, 1).strip())]
                if len(heads) != 1:
                    continue
                body = [tr for tr, row in g[heads[0]:]]
                pp = par.get(body[0])
                if pp is None:
                    continue
                pos = list(pp).index(body[-1]) + 1
                ROMAN = {"Ⅰ": "Ⅳ", "Ⅱ": "Ⅴ", "Ⅲ": "Ⅵ"}
                for j, tr in enumerate(body):
                    cp = copy.deepcopy(tr)
                    c0 = cells(cp)[0] if cells(cp) else None
                    if c0 is not None:
                        set_cell(c0, re.sub(r"^\s*([ⅠⅡⅢ])", lambda m: ROMAN[m.group(1)], text(c0)))
                    pp.insert(pos + j, cp)
                    c1 = cells(tr)[0] if cells(tr) else None
                    if c1 is not None:
                        set_cell(c1, re.sub(r"당(반기|분기|기)", r"전\1", text(c1)))
                    tr.attrib["_keep"] = "1"
                n_tab += 1
                continue
            if hdr is None:
                continue
            r0, hc, a0, b0 = hdr
            tail = os.environ.get("SPC_EXPAND_TAIL") == "1"
            for r, (tr, row) in enumerate(g):
                new = []
                for c, a, b in row:
                    if a >= a0 and (tail or a <= b0):
                        cc = copy.deepcopy(c)
                        if "ADELIM" in cc.attrib:
                            try:
                                cc.attrib["ADELIM"] = str(int(cc.attrib["ADELIM"]) + (b0 - a0 + 1))
                            except ValueError:
                                pass
                        new.append(cc)
                if not new:
                    continue
                last = [c for c, a, b in row if a >= a0 and (tail or a <= b0)][-1]
                pos = list(tr).index(last)
                for j, cc in enumerate(new):
                    tr.insert(pos + 1 + j, cc)
                if r == r0:
                    hcp = new[0]
                    ht = text(hcp)
                    if "(당)" in ht:
                        ht2 = ht.replace("(당)", "(전)")
                        ht2 = re.sub(r"\s*(반기말|분기말)", "말", ht2)
                    else:
                        ht2 = re.sub(r"당(반기|분기|기)(말)?", lambda m: "전기말" if m.group(2) else "전" + m.group(1), ht)
                    set_cell(hcp, ht2)
            cg = t.find("COLGROUP")
            if cg is not None:
                cols = list(cg)
                if len(cols) > a0:
                    if tail:
                        for c in cols[a0:]:
                            cg.append(copy.deepcopy(c))
                    else:
                        for kk, c in enumerate(cols[a0:b0 + 1]):
                            cg.insert(list(cg).index(cols[min(b0, len(cols) - 1)]) + 1 + kk, copy.deepcopy(c))
                    tot = sum(int(c.attrib.get("WIDTH", "0") or 0) for c in cg)
                    cg.attrib["WIDTH"] = str(tot)
                    t.attrib["WIDTH"] = str(tot)
            n_tab += 1
        if only is not None:
            self.issues.append(f"[반기] 기준 보고서 손익·현금흐름 표에 전기 묶음이 없어 만듦(값 = 기준 당기 = 이번 전기): {n_tab}개 - 확인")
            return n_tab > 0
        self.issues.append(f"[반기] 제1기 보고서를 기준으로 전기 열을 만듦: 숫자 표 {n_tab}개, 표지 {n_cov}개, 제목 {n_ttl}개 - 자본변동표 전기 블록은 확인")
        return True

    def _annual_key(self, ga, label, occ, rel, wb):
        apc, summary = annual_pc(ga)
        if not apc:
            return None
        (ca, cb), _ = apc
        wa = cb - ca + 1
        if summary:
            rel = 0
        elif wb == 2 * wa:
            if rel < wa:
                return "3M"
            rel -= wa
        elif wb != wa:
            return None
        n = lab_key(label)
        rows = [row for tr, row in ga if lab_key(row_label(row, ca)) == n]
        if len(rows) <= occ:
            cand = sorted(((sim(label, row_label(row, ca)), row) for tr, row in ga), key=lambda x: -x[0])
            rows = [cand[0][1]] if cand and cand[0][0] >= 0.8 else []
            occ = 0
        if not rows:
            return None
        cell = next((c for c, a, b in rows[occ] if a == ca + rel), None)
        return parse_num(text(cell)) if cell is not None and text(cell) != "" else None

    def _net_contra(self, nv, unit):
        ""
        p, sg = self.last_pair
        nxt = [q for q in self.pool.pairs if q["sheet"] == p["sheet"] and q["col"] == p["col"]
               and p["row"] < q["row"] <= p["row"] + 8 and re.search(r"할인(발행)?차금", q["label"])
               and q.get("parts", [None])[:1] == p.get("parts", [None])[:1]]
        q = next((q for q in nxt if q["cur"] or q["prev"]), None)
        if q is None or "할인" in p["label"]:
            return nv
        self.issues.append(f"[정리] '{p['label'][:20]}' 표에 할인차금 행이 없어 '{q['label'][:20]}' 순액으로 표시")
        net = dict(p, cur=p["cur"] + q["cur"], prev=p["prev"] + q["prev"])
        self.last_pair = (net, sg)
        return self.pool.cur_of(net, unit, sg)

    def q3_value(self, label):
        ""
        k = lambda x: re.sub(r"(반기|분기)순", "당기순", lab_key(x))

        isp = sorted(((sim(label, p["label"]), p) for p in self.pool.pairs if p["sheet"] == "IS" and p["code"]), key=lambda x: -x[0])
        if isp and isp[0][0] >= 0.85 and not re.match(r"^\s*[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]", label):
            q = next((q for q in self.pool.q3 if q["code"] == isp[0][1]["code"]), None)
            if q is not None:
                return q["cur"]

        sc = sorted(((1.0 if k(label) == k(q["label"]) else difflib.SequenceMatcher(None, k(label), k(q["label"])).ratio(), q)
                     for q in self.pool.q3), key=lambda x: -x[0])
        if not sc or sc[0][0] < 0.95:

            allp = sorted(((sim(label, p["label"]), p) for p in self.pool.pairs if p["sheet"] == "IS"), key=lambda x: -x[0])
            if self.pool.q3 and allp and allp[0][0] >= 0.99 and allp[0][1]["cur"] == 0:
                return Decimal(0)
            return None
        return sc[0][1]["cur"]

    def label_trace(self, label, unit, prefer, rel, exact=False, ref=None, fuzzy=False):
        ""
        if GENERIC.match(label.strip()):
            return None, "못 찾음(합계)"
        CFSYN = ((r"유동화대출채권의?(취득|양수)", "유동화대출채권의양수"), (r"유동화대출채권의?이자수익", "유동화자산이자수익"),
                 (r"유동화사채의?발행", "유동화사채의발행"), (r"유동화사채의?이자비용", "유동화사채이자비용"))
        def key(x):
            k = re.sub(r"의(감소|증가)(\((증가|감소)\))?$|증감$", "증감", lab_key(x))
            for a, b in CFSYN:
                k = re.sub(a, b, k)
            return k
        def lsim(a, b):
            a, b = norm_label(a), norm_label(b)
            if not a or not b:
                return 0.0
            if a == b:
                return 1.0
            m = difflib.SequenceMatcher(None, a, b)
            lcs = m.find_longest_match(0, len(a), 0, len(b)).size
            return 0.5 * lcs / max(len(a), len(b)) + 0.5 * m.ratio()
        score = lsim if fuzzy else (lambda x, y: sim(x, y))
        cash_ = self._cash_pair(label, prefer)
        if cash_ is not None:
            p = cash_
        else:
            sc = sorted(((score(key(label), key(p["label"])) + (0.01 if p["cur"] else 0), p)
                         for p in self.pool.pairs if p["sheet"] in prefer), key=lambda x: -x[0])
            if not sc or sc[0][0] < (0.99 if exact else 0.6 if fuzzy else 0.75):
                return None, "못 찾음"
            if exact and len(sc) > 1 and sc[1][0] >= 0.99 and sc[1][1]["row"] != sc[0][1]["row"] \
                    and sc[1][1]["cur"] != sc[0][1]["cur"]:
                return None, "못 찾음(같은 이름 여럿)"
            rivals = [x for x in sc[1:] if x[0] > sc[0][0] - 0.05 and x[1]["row"] != sc[0][1]["row"] and (x[1]["cur"] or not sc[0][1]["cur"])]
            if sc[0][0] < 0.85 and rivals:
                return None, "못 찾음(후보 여럿)"
            p = sc[0][1]
        self._lt_last = p
        self.stats["label_traced"] += 1
        if not exact:
            self.stats["unresolved"] -= 1
        sgn = 1
        self.last_pair = None
        if (ref and p["cur"] and p["sheet"] == "CF" and (ref < 0) != (p["cur"] < 0)
                and re.search(r"유출|지급|납부|상환|취득|감소", label)
                and not (os.environ.get("SPC_CF_DELTA_SIGN", "1") != "0" and DELTA.search(label))):
            sgn = -1
        if (unit != 1 and not is_won(p) and p.get("cur") and os.environ.get("SPC_WON_BY_STMT", "1") != "0"
                and p.get("sheet") not in ("BS", "IS", "CF")
                and not (getattr(self, "cur_tbl", None) is not None and re.search(r"좌\s*수|기준\s*가격", text(self.cur_tbl)))):
            if not hasattr(self, "_stmt_won"):
                self._stmt_won = {abs(Decimal(str(q_["cur"]))) for q_ in self.pool.pairs if q_.get("sheet") in ("BS", "IS", "CF") and q_.get("cur") and abs(q_["cur"]) >= 1000}
            if abs(Decimal(str(p["cur"]))) in self._stmt_won:
                p = dict(p, won=True)
        self.last_won = p["cur"] * sgn if unit != 1 and is_won(p) else None
        self.last_pair = (p, sgn)
        return self.pool.cur_of(p, unit, sgn), f"이름 {p['sheet']}!{p['row']}"

    CASH_ACC = re.compile(r"^(현금|보통예금|당좌예금|기업자유예금|외화예금|외화보통예금|요구불예금|MMDA|저축예금|자유저축예금)$")

    def _cash_pair(self, label, prefer):
        ""
        if os.environ.get("SPC_DSD_CASH_SUM", "1") == "0" or "BS" not in tuple(prefer):
            return None
        if not re.fullmatch(r"현금및현금(성자산|등가물)", norm_label(label)):
            return None
        bs = {}
        for p in self.pool.pairs:
            if p["sheet"] == "BS":
                bs.setdefault(p["row"], p)
        if any(re.fullmatch(r"현금및현금(성자산|등가물)", norm_label(p["label"])) for p in bs.values()):
            return None
        acc = [p for p in bs.values() if self.CASH_ACC.match(norm_label(p["label"]))]
        if not acc:
            return None
        cur = sum((p["cur"] or 0) for p in acc)
        prev = sum((p["prev"] or 0) for p in acc)
        cf = [p for p in self.pool.pairs if p["sheet"] == "CF" and re.search(r"(기말|반기말|분기말)의?현금", norm_label(p["label"]))]
        if not cf or not any(p["cur"] is not None and abs(p["cur"] - cur) <= 1 for p in cf):
            return None
        q = dict(acc[0])
        q.update(label="현금및현금성자산(" + "+".join(str(p["label"]) for p in acc if p["cur"] or p["prev"]) + ")", cur=cur, prev=prev)
        return q

    def insert_annual_children(self, t, g, before, pc, unit, ti):
        ""
        ga = self.amap[id(t)]
        lab = lambda row: (row_label(row, 99) or "").strip()
        strip = lambda x: norm_label(re.sub(r"^\s*([0-9]+|[가-하])\.\s*", "", x))
        base_parents = {strip(lab(row)): r for r, (tr, row) in enumerate(g) if re.match(r"^\d+\.", lab(row))}
        base_kids = {strip(lab(row)) for tr, row in g if re.match(r"^[가-하]\.", lab(row))}
        adds, cur_par = [], None
        for tr, row in ga:
            l = lab(row)
            if re.match(r"^\d+\.", l):
                cur_par = strip(l)
                continue
            if not re.match(r"^[가-하]\.", l) or cur_par not in base_parents or strip(l) in base_kids:
                continue
            best = max(((sim(strip(l), p["label"]), p) for p in self.pool.pairs
                        if p["sheet"] in ("IS",) and p["col"] == 0 and p["cur"]), key=lambda x: x[0], default=(0, None))
            if best[0] < 0.9:
                continue
            adds.append((cur_par, l, abs(self.pool.cur_of(best[1], unit))))

        kids_now = [strip(lab(row)) for tr, row in g if re.match(r"^[가-하]\.", lab(row))] + [strip(a[1]) for a in adds]
        for par in base_parents:
            want = r"환입|평가이익|환산이익" if "유입이없는" in par else r"상각비|평가손실|환산손실" if "유출이없는" in par else None
            if not want:
                continue
            for p in self.pool.pairs:
                if p["sheet"] == "IS" and p["col"] == 0 and p["code"] and p["cur"] and re.search(want, p["label"]) \
                        and max((sim(norm_label(p["label"]), k_) for k_ in kids_now), default=0) < 0.8:
                    n_kids = 0
                    for tr_, row_ in g[base_parents[par] + 1:]:
                        if not re.match(r"^[가-하]\.", lab(row_)):
                            break
                        n_kids += 1
                    n_kids += sum(1 for a_ in adds if a_[0] == par)
                    nm_ = re.sub(r"^\s*[가나다라마바사아자차카타파하](?:\.\s*|\s+)(?=\S)", "", str(p["label"]).strip()) if os.environ.get("SPC_GANA_SPACE", "1") != "0" else p["label"]
                    adds.append((par, f"{'가나다라마바사'[n_kids]}. {nm_}", abs(self.pool.cur_of(p, unit))))
                    kids_now.append(norm_label(p["label"]))
        if not adds:
            return g, before
        (ca, cb), (pa, pb) = pc
        for par, l, v in adds:
            pr = base_parents[par]
            ptr, prow = g[pr]
            new = copy.deepcopy(ptr)
            for c in cells(new):
                c.attrib.pop("ROWSPAN", None)
            nrow = grid_row(new)
            labs = [x for x in nrow if x[1] < ca]
            for j, (cell, a, b) in enumerate(labs):
                set_cell(cell, l if j == 0 else "")
            for cell, a, b in nrow:
                if a >= ca:
                    set_cell(cell, fmt_num(v) if ca <= a <= cb and a == ca else "-")
            parent = self._parent(t, ptr)
            parent.insert(list(parent).index(ptr) + 1, new)
            for cell, a, b in prow:
                if a == ca and (parse_num(text(cell)) or 0) == 0:
                    set_cell(cell, fmt_num(v))
            self.stats["inserted"] += 1
            self.issues.append(f"[추가] 표{ti} 연차 표 구성을 따라 하위 행 '{l[:20]}' 당기 {fmt_num(v)} - 문구 확인")
        g2 = grid(t)
        old_trs = [tr for tr, row in g]
        b2 = [before[old_trs.index(tr)] if tr in old_trs else [None for c in row] for tr, row in g2]
        return g2, b2

    def drop_dormant_rows(self, t, g, before, statement, ti):
        ""
        TOT = re.compile(r"합\s*계|총\s*계|^계$|소\s*계")
        if not statement and os.environ.get("SPC_KEEP_SHAREHOLDER", "1") != "0" and g and re.search(r"주\s*주\s*명|주주", re.sub(r"\s", "", text(g[0][1][0][0]) if g[0][1] else "")):
            return g, before
        out_g, out_b, gone = [], [], []
        labs_ = [row_label(row, 99).strip() for tr, row in g]
        hdr_zero = set()
        for k, (tr, row) in enumerate(g):
            if statement and os.environ.get("SPC_HDR_KEEP", "1") != "0" and re.match(r"^\d+\.", labs_[k]) and k + 1 < len(g) and re.match(r"^[가-하]\.", labs_[k + 1]):
                hdr_zero.add(k)
        under = set()
        for k in hdr_zero:
            j = k + 1
            while j < len(g) and re.match(r"^[가-하]\.", labs_[j]):
                under.add(j)
                j += 1
        for k_, ((tr, row), b) in enumerate(zip(g, before)):
            lab = row_label(row, 99).strip()
            nums = [parse_num(text(c)) for c, a, bb in row if c.tag != "TH" and parse_num(text(c)) is not None]
            olds = [x for x in b if x is not None]
            leaf = (re.match(r"^\d+\.", lab) and k_ not in hdr_zero or k_ in under) if statement else (lab and not TOT.search(lab) and not ROMAN_HEAD.match(lab))
            if leaf and not statement and self.annual is not None and re.search(r"증가|감소|기초|기말", lab):
                leaf = False
            if leaf and not statement and os.environ.get("SPC_KEEP_LIVE_CONTRACT", "1") != "0":
                ce_ = self.pool.info.get("당기말")
                rt_ = " ".join(text(c) for c, a, bb in row)
                ds_ = []
                for y, m, d in re.findall(r"(20\d\d)[.\-/](\d{1,2})[.\-/](\d{1,2})", rt_):
                    try:
                        ds_.append(dt.date(int(y), int(m), int(d)))
                    except ValueError:
                        pass
                try:
                    if ce_ and ds_ and max(ds_) > (ce_.date() if isinstance(ce_, dt.datetime) else ce_):
                        leaf = False
                except TypeError:
                    pass
            if leaf and statement and os.environ.get("SPC_CF_TAX_KEEP", "1") != "0":
                mk_ = re.search(r"(법인세|지방소득세)\s*(환급|납부)", re.sub(r"\s", "", lab))
                if mk_ and any(p["sheet"] == "CF" and p["col"] == 0 and p["cur"] and re.search(rf"법인세의?\s*{mk_.group(2)}", str(p["label"])) for p in self.pool.pairs):
                    leaf = False
            if leaf and not statement and os.environ.get("SPC_RF_KEEP_END", "1") != "0" and re.fullmatch(r"기말(금액|잔액)?", re.sub(r"[\s\xa0]", "", lab)) \
                    and any(re.fullmatch(r"기초(금액|잔액)?", re.sub(r"[\s\xa0]", "", l_)) for l_ in labs_):
                leaf = False
            if leaf and nums and all(x == 0 for x in nums) and any(o != 0 for o in olds) and not DELTA.search(lab):
                self._parent(t, tr).remove(tr)
                gone.append(lab)
                continue
            out_g.append((tr, row))
            out_b.append(b)
        if not gone:
            return g, before
        if not hasattr(self, "_gone"):
            self._gone = {}
        self._gone.setdefault(id(t), []).extend(gone)
        if statement:
            n = 0
            for tr, row in out_g:
                c0 = row[0][0]
                l = text(c0)
                if ROMAN_HEAD.match(l.strip()) or not re.match(r"^\s*\d+\.", l):
                    n = 0 if ROMAN_HEAD.match(l.strip()) else n
                    continue
                n += 1
                set_cell(c0, re.sub(r"^\s*\d+\.", f"{n}.", l, 1))
        self.issues.append(f"[정리] 표{ti} 당기·전기 모두 0이 된 계정 행 삭제: {', '.join(x[:20] for x in gone)}")
        return grid(t), out_b

    def drop_zero_delta_rows(self, t, g, before):
        GANA = "가나다라마바사아자차카타파하"
        keep_g, keep_b, dropped = [], [], 0
        for (tr, row), b in zip(g, before):
            lab = row_label(row, 99).strip()
            nums = [parse_num(text(c)) for c, a, bb in row if parse_num(text(c)) is not None]
            if DELTA.search(lab) and re.match(r"^[가-하]\.", lab) and nums and all(x == 0 for x in nums):
                parent = self._parent(t, tr)
                parent.remove(tr)
                dropped += 1
                continue
            keep_g.append((tr, row))
            keep_b.append(b)
        if not dropped:
            return g, before
        n = 0
        for tr, row in keep_g:
            c0 = row[0][0]
            lab = text(c0)
            if re.match(r"^\s*\d+\.", lab):
                n = 0
            m = re.match(r"^\s*([가-하])\.", lab)
            if m:
                set_cell(c0, GANA[n] + lab[lab.index("."):] if n < len(GANA) else lab)
                n += 1
        self.issues.append(f"[정리] 당기·전기 모두 0인 증감 행 {dropped}개를 지우고 번호를 다시 매김")
        g2 = grid(t)
        return g2, keep_b

    def insert_note_rows(self, t, g, before, pc, ti):
        ""
        src = [p for p in self.table_src.get(id(t), []) if p["sheet"] == "주석"]
        if not src or not pc:
            return g, before
        sec = max({p["sec"] for p in src}, key=lambda h: sum(1 for p in src if p["sec"] == h))
        used = {p["row"] for p in src}
        new_rows = {}
        for p in self.pool.pairs:
            if p["sheet"] == "주석" and p["sec"] == sec and p["row"] not in used and p["prev"] == 0 and p["cur"] != 0:
                new_rows.setdefault(p["row"], []).append(p)

        sec_labels = [p["label"] for p in self.pool.pairs if p["sheet"] == "주석" and p["sec"] == sec]
        dsd_labels = [row_label(row, 99) for tr, row in g[1:] if any(parse_num(text(c)) is not None for c, a, b in row)]
        hits = sum(1 for l in dsd_labels if max((sim(l, x) for x in sec_labels), default=0) > 0.6)
        if not dsd_labels or hits * 2 < len(dsd_labels) or len(src) < 2:
            return g, before
        new_rows = {r: ps for r, ps in new_rows.items()
                    if max((sim(ps[0]["label"], l) for l in dsd_labels), default=0) < 0.9
                    and not any(norm_label((ps[0]["parts"] or [ps[0]["label"]])[-1]) == norm_label(l.split()[-1] if l.split() else l)
                                for l in dsd_labels)}
        if new_rows and os.environ.get("SPC_NOTE_ROW_NOTOT", "1") != "0":

            c0 = lambda p: p.get("col", 0) == 0
            allrows = {}
            for p in self.pool.pairs:
                if p["sheet"] == "주석" and p["sec"] == sec and c0(p):
                    allrows[p["row"]] = p
            def is_tot(r, ps):
                p0 = next((p for p in ps if c0(p)), ps[0])
                if re.search(r"[가-힣A-Za-z]", re.sub(r"\(주\d*\)", "", str(p0["label"] or ""))) and not re.fullmatch(r"\s*[\d,.\-]*\s*", str(p0["label"] or "")):
                    lab_ok = True
                else:
                    lab_ok = False
                rest = sum((q["cur"] or 0) for rr, q in allrows.items() if rr < r and not TOT.search(str(q["label"])))
                return (not lab_ok) or (p0["cur"] and rest and abs((p0["cur"] or 0) - rest) < 2 and len(allrows) >= 3 and r == max(allrows))
            TOT = re.compile(r"합\s*계|총\s*계|^계$")
            new_rows = {r: ps for r, ps in new_rows.items() if not is_tot(r, ps)}
        if not new_rows:
            return g, before
        TOT = re.compile(r"합\s*계|총\s*계|^계$")
        if os.environ.get("SPC_NOTE_ROW_GUARD", "1") != "0":

            a_tot = next((p for p in self.pool.pairs if p["sheet"] == "주석" and p["sec"] == sec and p.get("col", 0) == 0
                          and TOT.search(str(p["label"]))), None)
            used_sum = sum((p["cur"] or 0) for p in src if p.get("col", 0) == 0 and not TOT.search(str(p["label"])))
            new_sum = sum(abs(ps[0]["cur"] or 0) for ps in new_rows.values())
            big = max((abs(parse_num(text(c)) or 0) * (1000 if self.cur_unit != 1 else 1) for tr, row in g for c, a, b in row[1:]), default=0)
            if (a_tot is not None and a_tot["cur"] and used_sum == a_tot["cur"]) or (big and new_sum > big):
                self.issues.append(f"[확인] 표{ti} 주석: A 구역에 새 행 {len(new_rows)}개가 있지만 표 합계가 이미 맞아(세부 명세로 봄) 넣지 않음")
                return g, before
        tot_idx = next((k for k, (tr, row) in enumerate(g) if TOT.search(" ".join(text(c) for c, a, b in row))), None)
        detail = [k for k, (tr, row) in enumerate(g) if any(parse_num(text(c)) is not None for c, a, b in row)
                  and (tot_idx is None or k < tot_idx)]
        if not detail:
            return g, before
        (ca, cb), (pa, pb) = pc
        model_tr = g[detail[-1]][0]
        parent = self._parent(t, model_tr)
        anchor = g[tot_idx][0] if tot_idx is not None else None
        for r, ps in sorted(new_rows.items()):
            new = copy.deepcopy(model_tr)
            for c in cells(new):
                c.attrib.pop("ROWSPAN", None)
            row = grid_row(new)
            labs = [x for x in row if parse_num(text(x[0])) is None and x[1] < ca]
            parts = ps[0]["parts"] or [ps[0]["label"]]
            for j, (cell, a, b) in enumerate(labs):
                set_cell(cell, parts[j] if j < len(parts) else "")
            byc = {p["col"]: p for p in ps}
            nums = [x for x in row if x[1] >= ca]
            for cell, a, b in nums:
                if ca <= a <= cb:
                    p = byc.get(a - ca)
                    set_cell(cell, fmt_num(p["cur"]) if p else "-")
                else:
                    set_cell(cell, "-")
            pos = list(parent).index(anchor) if anchor is not None and anchor in list(parent) else len(list(parent))
            parent.insert(pos, new)
            self.stats["inserted"] += 1
            self.issues.append(f"[추가] 표{ti} 주석 새 행 '{' / '.join(parts)}' 당기 {fmt_num(ps[0]['cur'])} - 문구 확인")
        g2 = grid(t)
        old_trs = [tr for tr, row in g]
        b2 = []
        for tr, row in g2:
            if tr in old_trs:
                b2.append(before[old_trs.index(tr)])
            else:
                b2.append([Decimal(0) if parse_num(text(c)) is not None else None for c, a, b in row])
        return g2, b2

    def _set_total(self, cell, det_cells, newv):
        ""
        tot = sum(newv)
        wons = [self.won.get(id(c)) for c in det_cells]
        if self.cur_unit != 1 and det_cells and all(w is not None for w in wons):
            wsum = sum(wons)
            t2 = (wsum / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP")
            diff = t2 - tot
            if diff and abs(diff) <= len(det_cells):
                if os.environ.get("SPC_LR_ROUND", "1") != "0":
                    nv = list(newv)
                    s1 = 1 if diff > 0 else -1
                    for _ in range(int(abs(diff))):
                        k = min(range(len(nv)), key=lambda j: abs(wons[j] / 1000 - (nv[j] + s1)))
                        nv[k] += s1
                    for j in range(len(nv)):
                        if nv[j] != newv[j]:
                            set_cell(det_cells[j], fmt_num(nv[j]))
                    tot = t2
                else:
                    k = max(range(len(newv)), key=lambda j: abs(newv[j]))
                    if set_cell(det_cells[k], fmt_num(newv[k] + diff)):
                        tot = t2
            self.won[id(cell)] = wsum
        return set_cell(cell, fmt_num(tot))

    def fix_totals(self, g, before, ti):
        ""
        TOT = re.compile(r"합\s*계|총\s*계|^계$|소\s*계")
        start = 0
        for r, (tr, row) in enumerate(g):
            lab = " ".join(text(c) for c, a, b in row if parse_num(text(c)) is None)
            if not TOT.search(lab.strip()):
                continue
            for j, (cell, a, b) in enumerate(row):
                old = before[r][j] if j < len(before[r]) else None
                if old is None:
                    continue
                det = []
                for rr in range(start, r):
                    for (c2, a2, b2), o2 in zip(g[rr][1], before[rr]):
                        if a2 == a and o2 is not None:
                            det.append((c2, o2))
                if not det or sum(o for c2, o in det) != old or not any(o for c2, o in det):
                    continue
                newv = [parse_num(text(c2)) for c2, o in det]
                if any(x is None for x in newv):
                    continue
                if self._set_total(cell, [c2 for c2, o in det], newv):
                    self.stats["traced"] += 1
                    key = re.sub(r"\s+", " ", lab).strip()[:12]
                    self.issues = [x for x in self.issues if not (f"표{ti} '" in x and key in x and "비움" in x)]
            start = r + 1
        self._fix_parents(g, before)

    def _fix_parents(self, g, before):
        lab = lambda row: (row_label(row, 99) or "").strip()
        kids_of = {}
        for r, (tr, row) in enumerate(g):
            if re.match(r"^\d+\.", lab(row)):
                kids, q = [], r + 1
                while q < len(g) and re.match(r"^[가-하]\.", lab(g[q][1])):
                    kids.append(q)
                    q += 1
                if kids:
                    kids_of[r] = kids
        tops = [r for r, (tr, row) in enumerate(g) if re.match(r"^\d+\.", lab(row))]
        for r, kids in list(kids_of.items()) + [(r, [t for t in tops if t < r]) for r in tops]:
            if not kids:
                continue
            row = g[r][1]
            sg = {q: (-1 if r in tops and q in tops and re.search(r"차\s*감", lab(g[q][1])) else 1) for q in kids}
            if any(v < 0 for v in sg.values()):
                for j, (cell, a, b) in enumerate(row):
                    old = before[r][j] if j < len(before[r]) else None
                    det = [(c2, o2, sg[q]) for q in kids for (c2, a2, b2), o2 in zip(g[q][1], before[q]) if a2 == a and o2 is not None]
                    if old is None or not det or sum(o * s_ for c2, o, s_ in det) != old or not any(o for c2, o, s_ in det):
                        continue
                    newv = [parse_num(text(c2)) for c2, o, s_ in det]
                    if any(x is None for x in newv):
                        continue
                    set_cell(cell, fmt_num(sum(x * s_ for x, (c2, o, s_) in zip(newv, det))))
                    self.stats["traced"] += 1
                continue
            for j, (cell, a, b) in enumerate(row):
                old = before[r][j] if j < len(before[r]) else None
                if old is None:
                    continue
                det = [(c2, o2) for q in kids for (c2, a2, b2), o2 in zip(g[q][1], before[q]) if a2 == a and o2 is not None]
                if not det or sum(o for c2, o in det) != old or not any(o for c2, o in det):
                    continue
                newv = [parse_num(text(c2)) for c2, o in det]
                if any(x is None for x in newv):
                    continue
                if self._set_total(cell, [c2 for c2, o in det], newv):
                    self.stats["traced"] += 1

    def _tax_src(self):
        if hasattr(self, "_tax"):
            return self._tax
        ws = self.pool.wb["세무조정"] if "세무조정" in self.pool.wb.sheetnames else None
        T = dict(ik=[], son=[], yubo=[], val={})
        if ws is None:
            self._tax = None
            return None
        sec = None
        for r in range(1, ws.max_row + 1):
            a = ws.cell(r, 1).value
            k = re.sub(r"[\s&및.·]", "", str(a)) if a is not None else ""
            if k.startswith("익금산입") and "손금불산입" in k:
                sec = "ik"
                continue
            if k.startswith("손금산입") and "익금불산입" in k:
                sec = "son"
                continue
            if k.startswith("3") and "유보" in k:
                sec = "yubo"
                continue
            if k in ("당기순이익(손실)", "각사업연도소득금액", "이월결손금공제", "과세표준"):
                T["val"][k] = D(ws.cell(r, 3).value)
                sec = None
                continue
            if k.startswith(("1", "2", "4", "5")) and len(k) > 3 and not k[1:2].isdigit():
                sec = None
            if sec in ("ik", "son") and isinstance(a, str) and k not in ("과목", "") and isinstance(ws.cell(r, 2).value, (int, float)):
                if ws.cell(r, 2).value:
                    T[sec].append((a.strip(), D(ws.cell(r, 2).value)))
            if sec == "yubo" and isinstance(a, str) and k not in ("구분", ""):
                v = [D(ws.cell(r, c).value) for c in (2, 3, 4, 5)]
                if any(v):
                    T["yubo"].append((a.strip(), v))
        self._tax = T
        return T

    def _k(self, x, unit):
        x = Decimal(x)
        return x if unit == 1 else (x / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP")

    def tax_table(self, t, g, unit, ti):
        T = self._tax_src()
        if not T:
            return False
        hdr = " ".join(text(c) for tr, row in g[:2] for c, a, b in row)
        body = re.sub(r"\s", "", text(t))
        if "일시적차이" in hdr and "익금산입" in body and "과세표준" in body:
            return self._tax_calc(t, g, unit, ti, T)
        if "기초" in hdr and "기말" in hdr and "증감" in hdr and len(g) <= 12:
            return self._tax_yubo(t, g, unit, ti, T)
        return False

    def _rebuild(self, t, g, start, end, model_tr, items, fill):
        ""
        parent = self._parent(t, g[start][0] if start < len(g) else model_tr)
        anchor = g[end][0] if end < len(g) else None
        for k in range(start, end):
            parent.remove(g[k][0])
        for it in items:
            new = copy.deepcopy(model_tr)
            fill(grid_row(new), it)
            pos = list(parent).index(anchor) if anchor is not None else len(list(parent))
            parent.insert(pos, new)

    def _tax_calc(self, t, g, unit, ti, T):
        yubo_names = {norm_label(n) for n, v in T["yubo"]}
        lab = lambda k: norm_label(row_label(g[k][1], 1))
        idx = {lab(k): k for k in range(len(g))}
        ki = next((k for k in range(len(g)) if lab(k).startswith("익금산입")), None)
        ks = next((k for k in range(len(g)) if lab(k).startswith("손금산입")), None)
        kt = next((k for k in range(len(g)) if lab(k).startswith("각사업연도")), None)
        if None in (ki, ks, kt) or not (ki < ks < kt):
            return False
        model = g[ki + 1][0] if ki + 1 < ks else g[ks + 1][0] if ks + 1 < kt else None
        if model is None:
            return False
        model = copy.deepcopy(model)
        def put_row(row, temp, perm, total=None):
            cs = [c for c, a, b in row[1:]]
            if len(cs) >= 3:
                set_cell(cs[0], fmt_num(self._k(temp, unit)))
                set_cell(cs[1], fmt_num(self._k(perm, unit)))
                set_cell(cs[2], "" if total is None else fmt_num(self._k(total, unit)))
        def items(lst):
            return [(n, v, norm_label(n) in yubo_names) for n, v in lst]
        def fill(row, it):
            n, v, temp = it
            set_cell(row[0][0], n)
            put_row(row, v if temp else Decimal(0), Decimal(0) if temp else v)

        for k0, lst in ((ki, T["ik"]), (ks, T["son"])):
            tm = sum(v for n, v, tp in items(lst) if tp)
            pm = sum(v for n, v, tp in items(lst) if not tp)
            put_row(g[k0][1], tm, pm, tm + pm)

        for key, name in (("당기순이익(손실)", "법인세비용차감전순이익"), ("각사업연도소득금액", "각사업연도소득금액"),
                          ("이월결손금공제", "이월결손금공제"), ("과세표준", "과세표준")):
            stem = norm_label(re.sub(r"(순이익|금액)$", "", name))
            k = next((x for x in range(len(g)) if lab(x).startswith(stem)), None)
            if k is not None and key in T["val"]:
                cs = [c for c, a, b in g[k][1][1:]]
                if cs:
                    set_cell(cs[-1], fmt_num(self._k(T["val"][key], unit)))
        self._rebuild(t, g, ks + 1, kt, model, items(T["son"]), fill)
        g = grid(t)
        ki = next(k for k in range(len(g)) if norm_label(row_label(g[k][1], 1)).startswith("익금산입"))
        ks = next(k for k in range(len(g)) if norm_label(row_label(g[k][1], 1)).startswith("손금산입"))
        self._rebuild(t, g, ki + 1, ks, model, items(T["ik"]), fill)
        self.stats["traced"] += 1
        self.issues.append(f"[세무] 표{ti} 과세표준 계산표를 표준 A 세무조정으로 다시 짬(유보 명세에 있는 항목 = 일시적차이)")
        return True

    def _tax_yubo(self, t, g, unit, ti, T):
        cols = {}
        for tr, row in g[:3]:
            for c, a, b in row:
                if c.tag != "TH":
                    continue
                h = norm_label(text(c))
                if h.startswith("기초"):
                    cols[0] = a
                elif h == "증가":
                    cols[1] = a
                elif h == "감소":
                    cols[2] = a
                elif h.startswith("기말"):
                    cols[3] = a
        data = [k for k, (tr, row) in enumerate(g) if not all(c.tag == "TH" for c, a, b in row)]
        if not data or sorted(cols) != [0, 1, 2, 3]:
            return False
        model = copy.deepcopy(g[data[0]][0])
        def fill(row, it):
            n, v = it
            set_cell(row[0][0], n)
            for c, a, b in row[1:]:
                j = next((k for k, x in cols.items() if x == a), None)
                if j is not None:
                    set_cell(c, fmt_num(self._k(v[j], unit)))
        self._rebuild(t, g, data[0], data[-1] + 1, model, T["yubo"], fill)
        self.stats["traced"] += 1
        self.issues.append(f"[세무] 표{ti} 유보 증감표를 표준 A 세무조정 '유보금액'으로 다시 짬 - 부호 표시는 직전 보고서 관행 확인")
        return True

    def _is_equity(self, g):
        labs = [row_label(row, 1) for tr, row in g]
        rom = r"^(([ⅠⅡⅢⅣⅤⅥ]|I{1,3}|IV|VI{0,3})\.\s*)?\d{4}\.\d{2}\.\d{2}" if os.environ.get("SPC_EQ_ASCII_ROMAN", "1") != "0" \
            else r"^([ⅠⅡⅢⅣⅤⅥ]\.\s*)?\d{4}\.\d{2}\.\d{2}"
        if (sum(1 for l in labs if re.match(rom, l.strip())) >= 2
                and any("자본금" in norm_label(text(c)) for c, a, b in g[0][1])):
            return True
        if os.environ.get("SPC_EQ_DETECT_WIDE", "1") == "0":
            return False
        hd = " ".join(norm_label(text(c)) for tr_, row_ in g[:2] for c, a, b in row_)
        per = sum(1 for l in labs if re.search(r"\d{4}\.\d{1,2}\.\d{1,2}|(전|당)(반|분)?기(초|말)|기초자본|기말자본", re.sub(r"\s", "", l)))
        return per >= 2 and "자본금" in hd and bool(re.search(r"총계|합계|자본총계|계$", hd))

    def roll_equity(self, g, ti):
        ""
        blocks, cur = [], None
        for k, (tr, row) in enumerate(g):
            l = row_label(row, 1).strip()
            if EQ_HEAD.match(l):
                cur = []
                blocks.append(cur)
            if cur is not None:
                cur.append(k)
        if len(blocks) < 2:
            return
        P, C = blocks[0], blocks[1]

        def parts(B):

            while len(B) > 2 and not row_label(g[B[-1]][1], 1).strip() and os.environ.get("SPC_EQ_TAIL_FIX", "1") != "0":
                B = B[:-1]
            head, mid, tail = B[0], [], B[-1]
            body = [k for k in B[1:-1] if not re.match(r"^(?:[ⅡⅤ]|II|V)\.", row_label(g[k][1], 1).strip())]
            sub = [k for k in B[1:-1] if k not in body]
            return head, sub, body, tail
        ph, psub, pbody, pt = parts(P)
        ch, csub, cbody, ct = parts(C)

        nl = lambda k: re.sub(r"당기순(이익|손실|손익)\S*", "당기순손익", norm_label(row_label(g[k][1], 1))) if os.environ.get("SPC_EQ_NI_SAME", "1") != "0" \
            else norm_label(row_label(g[k][1], 1))
        if [nl(k) for k in pbody] != [nl(k) for k in cbody]:
            tbl_parent = self._parent(self.root, g[ph][0])
            anchor = g[pt][0]
            for k in pbody:
                tbl_parent.remove(g[k][0])
            pos = list(tbl_parent).index(anchor)
            for j, k in enumerate(cbody):
                tbl_parent.insert(pos + j, copy.deepcopy(g[k][0]))
            g = grid(self._table_of(g[ph][0]))
            blocks, cur = [], None
            for k, (tr, row) in enumerate(g):
                l = row_label(row, 1).strip()
                if EQ_HEAD.match(l):
                    cur = []
                    blocks.append(cur)
                if cur is not None:
                    cur.append(k)
            P, C = blocks[0], blocks[1]
            self.issues.append("[정리] 자본변동표 전기 변동 행을 직전 당기 변동 행 구성으로 바꿈")
        A = [p for p in self.pool.pairs if p["sheet"] == "자변"]
        alab = {}
        for p in A:
            alab.setdefault(p["row"], p["label"])
        cols = sorted({p["col"] for p in A})

        for kp, kc in zip(P, C):
            rp, rc = g[kp][1], g[kc][1]
            for (cp, ap, bp), (cc, ac, bc) in zip(rp[1:], rc[1:]):
                if text(cc) != "" or text(cp) != "":
                    set_cell(cp, text(cc))
                    self.stats["shift"] += 1

        hdr = [norm_label(text(c)) for c, a, b in g[0][1]]
        used_eq = set()
        names_ = {"자본금": 3, "자본잉여금": 4, "자본조정": 5, "기타포괄손익누계액": 6, "이익잉여금": 7, "결손금": 7, "총계": 8}
        eqfound_ = {}
        if os.environ.get("SPC_EQ_HDR_COLS", "1") != "0" and "자변" in self.pool.wb.sheetnames:

            try:
                ws_ = self.pool.wb["자변"]
                for r_ in ws_.iter_rows(min_row=1, max_row=15):
                    found_ = {}
                    for c_ in r_:
                        v_ = str(c_.value or "").replace(" ", "")
                        for n_ in ("자본금", "자본잉여금", "자본조정", "기타포괄손익누계액", "이익잉여금", "결손금"):
                            if v_.startswith(n_):
                                found_[n_] = c_.column
                        if v_ in ("총계", "합계", "계"):
                            found_["총계"] = c_.column
                    if "자본금" in found_ and ("총계" in found_ or len(found_) >= 3):
                        names_ = dict(names_, **found_)
                        eqfound_ = dict(found_)
                        if "이익잉여금" in found_ and "결손금" not in found_:
                            names_["결손금"] = found_["이익잉여금"]
                        if "결손금" in found_ and "이익잉여금" not in found_:
                            names_["이익잉여금"] = found_["결손금"]
                        break
            except Exception:
                pass
        if os.environ.get("SPC_EQ_ADD_COL", "1") != "0" and "자본잉여금" in eqfound_ and "자본조정" in eqfound_:

            try:
                nz_ = any(p["col"] == eqfound_["자본조정"] and p["cur"] != 0 for p in A)
                hd0_ = [norm_label(text(c)) for c, a, b in g[0][1]]
                has_sur = any("잉여금" in h and "이익" not in h for h in hd0_)
                j_adj = next((j for j, h in enumerate(hd0_) if "자본조정" in h), None)
                if nz_ and j_adj is not None and not has_sur:
                    tbl_ = self._table_of(g[0][0])
                    for r_i, tr_ in enumerate(tbl_.iter("TR")):
                        cs_ = cells(tr_)
                        if j_adj >= len(cs_):
                            continue
                        src_ = cs_[j_adj]
                        new_ = copy.deepcopy(src_)
                        tr_.insert(list(tr_).index(src_) + 1, new_)
                        if r_i == 0:
                            set_cell(src_, "자 본&cr;잉여금")
                            set_cell(new_, "자 본&cr;조 정")
                        elif text(new_) not in ("",):
                            set_cell(new_, "-")
                    g = grid(tbl_)
                    hdr = [norm_label(text(c)) for c, a, b in g[0][1]]
                    blocks_ = []
                    cur_ = None
                    for k, (tr, row) in enumerate(g):
                        if EQ_HEAD.match(row_label(row, 1).strip()):
                            cur_ = []
                            blocks_.append(cur_)
                        if cur_ is not None:
                            cur_.append(k)
                    if len(blocks_) >= 2:
                        C = blocks_[1]
                    self.issues.append(f"[확인] 표{ti} 자본변동표: A 자변에 자본조정(당기 0 아님) 열이 있어 '자본조정' 열을 자본잉여금·자본조정 두 열로 나눔 - 서식·전기 칸 확인")
            except Exception as e_:
                self.issues.append(f"[확인] 표{ti} 자본변동표 열 나누기 실패: {str(e_)[:60]}")
        def a_col(h):
            names = names_
            for n, c in names.items():
                if n in h or (n == "이익잉여금" and "잉여금" in h and "자본" not in h):
                    return c
            return None
        for kc in C:
            row = g[kc][1]
            lab = row_label(row, 1)
            if os.environ.get("SPC_EQ_ROWPICK", "1") != "0":

                strip_ = lambda x: re.sub(r"^\s*(?:[ⅠⅡⅢⅣⅤⅥ]+|[IVX]+|\d+)\s*\.\s*", "", str(x))
                kind_ = lambda x: "초" if re.search(r"기초|반기초|분기초", str(x)) else ("말" if re.search(r"기말|반기말|분기말", str(x)) else "")
                kl_ = kind_(lab)
                cand_ = [r for r in alab if kind_(alab[r]) == kl_] or list(alab)
                best = max(((sim(eq_norm(strip_(lab)), eq_norm(strip_(alab[r]))), r) for r in cand_), default=(0, None))
            else:
                best = max(((sim(eq_norm(lab), eq_norm(alab[r])), r)
                            for r in alab), default=(0, None))
            if best[0] < 0.6:
                olds = [parse_num(text(c)) for c, a, b in row[1:]]
                hit = None
                for r in alab:
                    pv = [p["prev"] for p in A if p["row"] == r]
                    if any(o not in (None, 0) and o in pv for o in olds):
                        hit = r
                        break
                if hit is None:
                    if any(o not in (None, 0) for o in olds):
                        self.issues.append(f"[확인] 자본변동표 '{lab[:30]}': A 자변에서 같은 행을 못 찾음")
                    continue
                best = (1, hit)
            for j, (cell, a, b) in enumerate(row[1:], 1):
                if text(cell) == "" and j >= len(hdr):
                    continue
                ac = a_col(hdr[j] if j < len(hdr) else "")
                p = next((p for p in A if p["row"] == best[1] and p["col"] == ac), None)
                if p is not None:
                    set_cell(cell, fmt_num(p["cur"]))
                    self.stats["traced"] += 1
            used_eq.add(best[1])
        if os.environ.get("SPC_EQ_DROP_ZERO", "1") != "0":

            try:
                drop_ = []
                for kc in C:
                    row_ = g[kc][1]
                    lab_ = row_label(row_, 1).strip()
                    if not re.match(r"^\d+\.", lab_):
                        continue
                    if re.search(r"당기순(손익|이익|손실)|순손익", lab_) and os.environ.get("SPC_EQ_KEEP_NI", "1") != "0":
                        continue
                    vals_ = [text(c) for c, a, b in row_[1:]]
                    if vals_ and all(v in ("-", "", "0") for v in vals_):
                        drop_.append(g[kc][0])
                if drop_ and len(drop_) < len([k for k in C if re.match(r"^\s*\d+\.", row_label(g[k][1], 1).strip())]):
                    for tr_ in drop_:
                        par_ = self._parent(self.root, tr_)
                        if par_ is not None:
                            par_.remove(tr_)
                    g = grid(self._table_of(g[0][0]))
                    blocks_ = []
                    cur_ = None
                    for k, (tr, row) in enumerate(g):
                        if EQ_HEAD.match(row_label(row, 1).strip()):
                            cur_ = []
                            blocks_.append(cur_)
                        if cur_ is not None:
                            cur_.append(k)
                    if len(blocks_) >= 2:
                        C = blocks_[1]
                    if os.environ.get("SPC_EQ_DROP_RENUM", "1") != "0":
                        nn_ = 0
                        for kc in C:
                            c0_ = g[kc][1][0][0]
                            if re.match(r"^\s*\d+\.", text(c0_)):
                                nn_ += 1
                                set_cell(c0_, re.sub(r"^\s*\d+\.", f"{nn_}.", text(c0_), count=1))
                    self.issues.append(f"[셋팅] 표{ti} 자본변동표 당기 변동 줄 중 모두 0인 {len(drop_)}줄 뺌")
            except Exception as e_:
                self.issues.append(f"[확인] 표{ti} 자본변동표 0줄 빼기 실패: {str(e_)[:60]}")
        if os.environ.get("SPC_EQ_ADD_ROWS", "1") != "0":
            rs_ = sorted(alab)
            r0 = next((r for r in rs_ if re.search(r"당(반|분)?기초", alab[r])), None)
            r1 = next((r for r in rs_ if r0 is not None and r > r0 and re.search(r"당(반|분)?기말", alab[r])), None)
            tail_k = next((k for k in reversed(C) if re.search(r"당(반|분)?기말", row_label(g[k][1], 1))), None)
            body_k = [k for k in C if re.match(r"^\s*\d+\.", row_label(g[k][1], 1).strip())]
            if r0 is not None and r1 is not None and tail_k is not None and body_k:
                miss = [r for r in rs_ if r0 < r < r1 and r not in used_eq
                        and any(p["cur"] for p in A if p["row"] == r and p["col"] in (3, 4, 5, 6, 7))]
                tr_tail = g[tail_k][0]
                par_ = self._parent(self.root, tr_tail)
                n_ = len(body_k)
                for r in miss:
                    nt = copy.deepcopy(g[body_k[-1]][0])
                    cs = grid_row(nt)
                    n_ += 1
                    nm_ = re.sub(r"^\s*\d+\.\s*", "", alab[r].strip())
                    first_ = False
                    if os.environ.get("SPC_EQ_DIV_FIRST", "1") != "0" and re.search(r"이익잉여금의\s*처분", nm_):

                        kids_ = self._base_re_kids()
                        if kids_ and all(re.sub(r"\s|^\d+\.", "", k) == "배당금" for k in kids_):
                            nm_ = "연차배당"
                        first_ = True
                    set_cell(cs[0][0], f"{n_}. " + nm_)
                    for j, (cell, a, b) in enumerate(cs[1:], 1):
                        ac = a_col(hdr[j] if j < len(hdr) else "")
                        p = next((p for p in A if p["row"] == r and p["col"] == ac), None)
                        set_cell(cell, fmt_num(p["cur"]) if p is not None and p["cur"] else "-")
                    if first_:
                        tr_first = g[body_k[0]][0]
                        p2_ = self._parent(self.root, tr_first)
                        p2_.insert(list(p2_).index(tr_first), nt)
                        nn_ = 0
                        for tr_ in list(p2_)[list(p2_).index(nt):list(p2_).index(tr_tail)]:
                            cs_ = cells(tr_)
                            if cs_ and re.match(r"^\s*\d+\.", text(cs_[0])):
                                nn_ += 1
                                set_cell(cs_[0], re.sub(r"^\s*\d+\.", f"{nn_}.", text(cs_[0]), count=1))
                        self.issues.append(f"[추가] 자본변동표 당기 변동 줄 '{nm_}'(A '{alab[r].strip()[:20]}') - 변동 줄 맨 앞, 이름 확인")
                        continue
                    par_.insert(list(par_).index(tr_tail), nt)
                    self.issues.append(f"[추가] 자본변동표 당기 변동 줄 '{alab[r].strip()[:30]}' - A 자변에 금액이 있는데 보고서에 없던 줄(이름은 A 그대로, 확인)")

    def _put(self, cell, nv, why, ti, label):
        if nv is not None and getattr(self, "last_won", None) is not None:
            self.won[id(cell)] = self.last_won
        if nv is None:
            self.issues.append(f"[확인] 표{ti} '{label[:30]}': 직전 값 '{text(cell)}' 출처를 A에서 못 찾음 - 비움")
            set_cell(cell, "")
            return
        ref_ = text(cell)
        if os.environ.get("SPC_NAV_DEC", "1") != "0" and re.search(r"기준\s*가격|좌\s*당", label or "") and not re.search(r"\.\d+", ref_) \
                and Decimal(nv) != Decimal(nv).quantize(Decimal(1)) and abs(Decimal(nv)) < 1000000:
            ref_ = "0.00"
        if not set_cell(cell, fmt_dec(nv, ref_)):
            self.issues.append(f"[확인] 표{ti} '{label[:30]}': 복합 셀이라 바꾸지 못함")

    def interim_period_words(self, tables):
        ""
        for t in tables:
            g = grid(t)
            alltxt = " ".join(text(c) for tr, row in g for c, a, b in row)
            w = "반기" if "전반기" in alltxt else "분기" if "전분기" in alltxt else None
            if not w:
                continue
            for tr, row in g:
                c = row[0][0]
                l0 = text(c)
                l1 = re.sub(r"\(\s*당기(초|말)\s*\)", lambda m: f"(당{w}{m.group(1)})", l0)
                if l1 != l0:
                    set_cell(c, l1)

    def flip_net_loss(self, tables):
        ""
        if os.environ.get("SPC_FLIP_BY_TOTAL", "0") == "1":
            done = set()
            for t in tables:
                g = grid(t)
                labs = [text(row[0][0]) if row else "" for tr, row in g]
                if not any("결손금처리" in x for x in labs) or not any("미처리결손금" in x for x in labs):
                    continue
                ni = next((k for k, x in enumerate(labs) if re.match(r"^\s*\d+\.\s*당기순(손실|이익|손익)", x)), None)
                bf = next((k for k, x in enumerate(labs) if "전기이월" in x), None)
                tot = next((k for k, x in enumerate(labs) if re.match(r"^\s*(Ⅰ|I)\.\s*미처리결손금", x)), None)
                if None in (ni, bf, tot):
                    continue
                if re.search(r"당기순\S*\(", labs[ni]):
                    done.add(id(t))
                    continue
                col = lambda k: {a: parse_num(text(c)) for c, a, b in g[k][1][1:]}
                N, B, T = col(ni), col(bf), col(tot)
                ncell = {a: c for c, a, b in g[ni][1][1:]}
                neg = False
                for a, v in N.items():
                    x = B.get(a)
                    tt = T.get(a + 1, T.get(a))
                    if v is None or x is None or tt is None:
                        continue
                    if abs(x - v - tt) <= 1 and abs(x + v - tt) > 1:
                        v = -v
                        set_cell(ncell[a], fmt_num(v))
                    neg = neg or v < 0
                if neg:
                    set_cell(g[ni][1][0][0], re.sub(r"당기순\S*", "당기순손실(이익)", labs[ni]))
                done.add(id(t))
            tables = [t for t in tables if id(t) not in done]
        for t in tables:
            for tr, row in grid(t):
                lab = text(row[0][0])
                if not re.match(r"^\s*\d+\.\s*당기순손실\s*$", lab):
                    continue
                vals = [parse_num(text(c)) for c, a, b in row[1:] if parse_num(text(c)) is not None]
                if not vals or vals[0] >= 0:
                    continue
                set_cell(row[0][0], re.sub(r"당기순손실", "당기순이익(손실)", lab))
                for c, a, b in row[1:]:
                    v = parse_num(text(c))
                    if v:
                        set_cell(c, fmt_num(-v))

    def roll_cp_issues(self, tables):
        ""
        ce = (self.pool.info or {}).get("당기말")
        cut = dt.datetime(ce.year, ce.month, ce.day) if ce else None
        for t in tables:
            g = grid(t)
            if not g or not re.search(r"구\s*분", row_label(g[0][1], 99)) or not any("발행일" in text(c) for c, a, b in g[0][1]):
                continue
            hdr = [text(c) for c, a, b in g[0][1]]
            try:
                i_iss, i_mat = next(i for i, h in enumerate(hdr) if "발행일" in h), next(i for i, h in enumerate(hdr) if "만기일" in h)
            except StopIteration:
                continue
            last = None
            for tr, row in g[1:]:
                if re.match(r"^\s*\d+\s*회차", text(row[0][0])):
                    last = (tr, row)
            if not last or len(last[1]) <= max(i_iss, i_mat):
                continue
            tr, row = last
            cells = [c for c, a, b in row]
            if not any(text(c).strip() == "미상환" for c in cells):
                continue
            try:
                mat = dt.datetime.strptime(text(cells[i_mat]).strip(), "%Y-%m-%d")
                iss = dt.datetime.strptime(text(cells[i_iss]).strip(), "%Y-%m-%d")
            except ValueError:
                continue
            if cut is None or mat > cut:
                continue
            for c in cells:
                if text(c).strip() == "미상환":
                    set_cell(c, "상환")
            new = copy.deepcopy(tr)
            self._parent(t, tr).insert(list(self._parent(t, tr)).index(tr) + 1, new)
            nc = [c for c, a, b in grid_row(new)]
            n = int(re.match(r"^\s*(\d+)", text(nc[0])).group(1)) + 1
            months = max(1, round((mat - iss).days / 30.4))
            import calendar
            y, m = divmod(mat.month - 1 + months, 12)
            y, m = mat.year + y, m + 1
            nmat = mat.replace(year=y, month=m, day=min(mat.day, calendar.monthrange(y, m)[1]))
            set_cell(nc[0], re.sub(r"\d+", str(n), text(nc[0]), count=1))
            set_cell(nc[i_iss], f"{mat:%Y-%m-%d}")
            set_cell(nc[i_mat], f"{nmat:%Y-%m-%d}")
            for k, h in enumerate(hdr):
                if "이자율" in h and k < len(nc):
                    set_cell(nc[k], "")
            self.issues.append(f"[확인] 회차 표: {n}회차(발행 {mat:%Y-%m-%d}) 줄 추가 - 이자율·만기일 확인")

    def flip_retained(self, tables):
        ""
        t = self._statement_table(tables, "BS")
        if t is None:
            return
        rows_ = [(tr, row) for tr, row in grid(t) if re.search(r"결손금", row_label(row, 99)) and not re.search(r"이익잉여금", row_label(row, 99))]
        if not rows_:
            return
        vals = [parse_num(text(c)) for tr, row in rows_ for c, a, b in row[1:] if parse_num(text(c)) is not None]
        if not any(v < 0 for v in vals[:2]):
            return
        for tr, row in rows_:
            lab = text(row[0][0])
            lab = re.sub(r"미처리결손금", "미처분이익잉여금(미처리결손금)", lab) if "미처리" in lab else re.sub(r"결손금", "이익잉여금(결손금)", lab, count=1)
            set_cell(row[0][0], lab)
            for c, a, b in row[1:]:
                v = parse_num(text(c))
                if v is not None and v != 0:
                    set_cell(c, fmt_num(-v))
        self.issues.append("[확인] 재무상태표 결손금 → 이익잉여금 전환: 줄 이름·부호를 '이익잉여금(결손금)' 관행으로 바꿈")

    def insert_new_accounts(self, tables):
        ""
        for sheet, key in (("BS", "자산"), ("IS", "수익")):
            t = self._statement_table(tables, sheet)
            if t is None:
                continue
            g = grid(t)
            pc = period_columns(g)
            if not pc:
                continue
            labels = [norm_label(row_label(row, 99)) for tr, row in g]
            accts = [p for p in self.pool.pairs if p["sheet"] == sheet and p["code"] and p["col"] == 0]
            for p in accts:
                if p["cur"] == 0 or (sheet, p["row"]) in self.consumed or any(norm_label(p["label"]) and norm_label(p["label"]) in l for l in labels):
                    continue
                if any(abs(sim(p["label"], l)) > 0.8 for l in labels):
                    continue

                sec = self._section_of(sheet, p["row"])
                idx = self._section_end(g, sec)
                if idx is None:
                    self.issues.append(f"[확인] {sheet} 새 계정 '{p['label']}' {fmt_num(p['cur'])}: 넣을 구역을 못 찾음")
                    continue
                cash_ = sheet == "BS" and (p["code"] in (101, 102, 103, 111) or re.search(r"보통예금|현금", p["label"]))
                if cash_ and any("현금및현금성자산" in re.sub(r"\s", "", l) for l in labels):
                    continue
                first = idx
                if cash_:
                    while first > 0 and re.match(r"^\d+\.", row_label(g[first - 1][1], 99).strip()):
                        first -= 1
                tr0, row0 = g[idx]
                new = copy.deepcopy(tr0)
                parent = self._parent(t, tr0)
                if cash_:
                    parent.insert(list(parent).index(g[first][0]), new)
                else:
                    parent.insert(list(parent).index(tr0) + 1, new)
                ng = grid_row(new)
                m = re.match(r"^\s*(\d+)\.", text(ng[0][0]))
                num = 1 if cash_ else (int(m.group(1)) + 1 if m else 1)
                name = "현금및현금성자산" if cash_ else (p["label"].split()[-1] if p["label"].split() else p["label"])
                ref = ""
                for tr2, row2 in g:
                    l2 = row_label(row2, 99)
                    mm = re.search(r"\(주석[\d,\s]+\)", l2)
                    if mm and sim(name, l2) > 0.6:
                        ref = mm.group(0)
                        break
                lab = f"{num}. {name}{ref}"
                set_cell(ng[0][0], lab)
                (ca, cb), (pa, pb) = pc
                m3 = {c for tr2, row2 in g[:3] for c2, a2, b2 in row2 if re.search(r"3\s*개\s*월", text(c2))
                      for c in range(a2, b2 + 1)}
                for cell, a, b in ng[1:]:
                    if text(cell):
                        v = p["cur"]
                        if a in m3 and ca <= a <= cb:
                            v = self.q3_value(p["label"])
                        set_cell(cell, (fmt_num(v) if v is not None else "") if ca <= a <= cb else "-")
                if cash_:
                    k_ = 1
                    for tr2, row2 in grid(t):
                        if tr2 is new:
                            k_ = 2
                            continue
                        if k_ >= 2:
                            l2 = text(row2[0][0])
                            mm = re.match(r"^(\s*)(\d+)\.(.*)$", l2, re.S)
                            if not mm:
                                break
                            set_cell(row2[0][0], f"{mm.group(1)}{k_}.{mm.group(3)}")
                            k_ += 1
                self.stats["inserted"] += 1
                self.issues.append(f"[추가] {sheet} 새 계정 행 '{lab}' 당기 {fmt_num(p['cur'])} - 주석 번호 확인")
                g = grid(t)
                labels = [norm_label(row_label(row, 99)) for tr, row in g]

    def cf_tax_split(self, tables):
        ""
        t = self._statement_table(tables, "CF")
        if t is None:
            return
        g = grid(t)
        pc = period_columns(g)
        if not pc:
            return
        (ca, cb), _ = pc
        cur_cell = lambda row: next((c for c, a, b in row if ca <= a <= cb and parse_num(text(c)) is not None), None)
        bs = {p["code"]: p["cur"] for p in self.pool.pairs if p["sheet"] == "BS" and p["code"] in (112, 134) and p["col"] == 0}
        dd = lambda v: Decimal(str(v)) if v not in (None, "") else Decimal(0)
        b1, b2 = dd(bs.get(112)), dd(bs.get(134))
        jr = {112: [], 134: []}
        if "분개" in self.pool.wb.sheetnames and os.environ.get("SPC_CF_TAX_JOURNAL", "1") != "0":
            for row in self.pool.wb["분개"].iter_rows(max_row=min(self.pool.wb["분개"].max_row or 3000, 3000), max_col=12, values_only=True):
                v_ = [x for x in row]
                cc_ = next((x for x in v_[5:8] if x in (112, 134)), None) if len(v_) >= 8 else None
                if cc_ and v_[2] == 116 and isinstance(v_[4], (int, float)):
                    jr[cc_].append(Decimal(str(v_[4])))
        for kind in ("납부", "환급"):
            a = [p for p in self.pool.pairs if p["sheet"] == "CF" and re.search(rf"법인세의?\s*{kind}", p["label"]) and p["col"] == 0]
            nat = next((row for tr, row in g if re.search(rf"법인세\s*{kind}", re.sub(r"\s", "", row_label(row, ca))) and "지방" not in row_label(row, ca)), None)
            loc = next((row for tr, row in g if re.search(rf"지방소득세\s*{kind}", re.sub(r"\s", "", row_label(row, ca)))), None)
            if len(a) != 1 or nat is None or loc is None:
                continue
            X = dd(a[0]["cur"])
            n_ = (X * b1 / (b1 + b2)).quantize(Decimal(1)) if (b1 + b2) != 0 else (X / Decimal("1.1")).quantize(Decimal(1))
            src_ = "재무상태표 잔액 비율"
            if kind == "환급":
                pr_ = [(x, y) for x in jr[112] for y in jr[134] if x + y == X]
                if pr_:
                    n_, src_ = pr_[-1][0], "조서 분개 계정별 금액"
            cn, cl = cur_cell(nat), cur_cell(loc)
            if cn is None or cl is None:
                continue
            old = (parse_num(text(cn)) or 0) + (parse_num(text(cl)) or 0)
            set_cell(cn, fmt_num(n_))
            set_cell(cl, fmt_num(X - n_))
            if old != X:
                for p in self.pool.pairs:
                    if p["sheet"] == "CF" and "기타" in p["label"] and p["col"] == 0 and dd(p["cur"]) == old - X:
                        self.consumed.discard((p["sheet"], p["row"]))
            self.issues.append(f"[정리] 현금흐름표 법인세 {kind} {fmt_num(X)} = 선급법인세 {fmt_num(n_)} + 선급지방소득세 {fmt_num(X - n_)}({src_})")

    def _note_blocks(self, sheet="주석"):
        ""
        wb_ = self.pool.wb
        if sheet is None:
            src = os.environ.get("SPC_BLOCK_SRC")
            if not src:
                return []
            import convert_A as _ca
            wbs = openpyxl.load_workbook(_ca.strip_pivots(_ca.as_xlsx(src)), data_only=True)
            out = []
            for n in wbs.sheetnames:
                if re.match(r"^[A-H][\.\-]|주석", n):
                    self.pool.wb_src = wbs
                    out += self._note_blocks(("__src__", n))
            return out
        if isinstance(sheet, tuple):
            ws = self.pool.wb_src[sheet[1]]
        elif sheet not in wb_.sheetnames:
            return []
        else:
            ws = wb_[sheet]
        maxc = min(ws.max_column, 40)
        grid_ = []
        for r in range(1, min(ws.max_row, 3000) + 1):
            grid_.append([(c, ws.cell(r, c).value) for c in range(1, maxc + 1) if ws.cell(r, c).value not in (None, "")])

        def segs(vals):
            out, cur = [], []
            for c, v in vals:
                if cur and c - cur[-1][0] > 1:
                    out.append(cur)
                    cur = []
                cur.append((c, v))
            if cur:
                out.append(cur)
            return out

        isnum = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
        blocks, done = [], set()
        sub = isinstance(sheet, str) and sheet not in ("주석", "자변")
        for i, vals in enumerate(grid_):
            for sg in segs(vals):
                if sub and not all(isinstance(v, str) for c, v in sg):
                    k_ = next((k for k, (c, v) in enumerate(sg) if isinstance(v, str) and re.fullmatch(r"\s*구\s*분\s*", v)), None)
                    if k_ is not None and all(isinstance(v, str) for c, v in sg[k_:]):
                        sg = sg[k_:]
                c0, c1 = sg[0][0], sg[-1][0]
                if (i, c0) in done or len(sg) < 2 or not all(isinstance(v, str) for c, v in sg):
                    continue
                inside = (lambda row: [(c, v) for c, v in row if c0 <= c <= c1]) if sub else (lambda row: [(c, v) for c, v in row if c0 - 1 <= c <= c1 + 3])
                hdr, j = list(sg), i + 1
                while j < len(grid_) and inside(grid_[j]) and all(isinstance(v, str) for c, v in inside(grid_[j])):
                    hdr += inside(grid_[j])
                    j += 1
                body = []
                while j < len(grid_) and inside(grid_[j]):
                    row = inside(grid_[j])
                    lab = next((v for c, v in row if isinstance(v, str) and v.strip()), None)
                    nums = {c: v for c, v in row if isnum(v)}
                    if lab and nums:
                        body.append((lab, nums))
                    elif sub and body:
                        break
                    done.add((j, row[0][0]))
                    j += 1
                if len(body) >= 2:
                    blocks.append((hdr, body))
        return blocks

    def rebuild_related_party(self, tables):
        ""
        if "_WP" not in self.pool.wb.sheetnames or os.environ.get("SPC_RP_WP", "1") == "0":
            return
        ce = self.pool.info.get("당기말")
        if not ce:
            return
        tag_ = f"{ce.year % 100:02d}.{ce.month:02d}"
        shs = [n for n in self.pool.wb.sheetnames if "특수관계자" in n and tag_ in n and "거래내역" not in n]
        if len(shs) != 1:
            return
        ws = self.pool.wb[shs[0]]
        grid_ = [[ws.cell(r, c).value for c in range(1, min(ws.max_column, 40) + 1)] for r in range(1, min(ws.max_row, 400) + 1)]
        nz = lambda v: re.sub(r"\s", "", str(v)) if v is not None else ""

        kcols = set()

        def read_block(word):
            for r, row in enumerate(grid_):
                for c in range(len(row) - 2):
                    if nz(row[c]) == "특수관계자" and nz(row[c + 1]) == "과목" and nz(row[c + 2]) == word and \
                            (any("천원" in nz(x) for rr in grid_[max(0, r - 3):r] for x in rr[c:c + 3]) or c in kcols):
                        rows, party, total = [], None, None
                        for row2 in grid_[r + 1:]:
                            p_, it, v = row2[c], row2[c + 1], row2[c + 2]
                            if p_ is None and it is None and v is None:
                                if rows:
                                    break
                                continue
                            if isinstance(p_, str) and re.sub(r"\s", "", p_) in ("합계", "계"):
                                total = v
                                break
                            if isinstance(p_, str) and p_.strip():
                                party = p_.strip()
                            if isinstance(it, str) and it.strip() and isinstance(v, (int, float)) and abs(v) >= 1 and party:
                                rows.append((party, it.strip(), v))
                        if rows and isinstance(total, (int, float)) and abs(sum(v for _, _, v in rows) - total) < 1:
                            kcols.add(c)
                            return rows, total
                        return None
            return None

        interim_ = self.annual is not None and os.environ.get("SPC_RP_INTERIM", "1") != "0"

        def find_table(capword):
            out = []
            for i, t in enumerate(tables):
                g = grid(t)
                if not g or [re.sub(r"\s", "", text(c)) for c, a, b in g[0][1]][:2] != ["특수관계자", "과목"] or len(g[0][1]) != 3:
                    continue
                if interim_:
                    if capword == "당기" and re.sub(r"\s", "", text(g[0][1][2][0])) in ("당반기", "당분기"):
                        out.append(t)
                    continue
                cap = " ".join(" ".join(x.itertext()) for x in tables[max(0, i - 2):i])
                if re.search(r"<\s*" + r"\s*".join(capword) + r"\s*>", cap):
                    out.append(t)
            return out[0] if len(out) == 1 else None

        tpl, old_cur = None, None
        for word in ("당기", "전기"):
            if word == "전기" and (os.environ.get("SPC_RP_PREV", "1") == "0" or interim_):
                continue
            blk = read_block(word)
            t = find_table(word)
            if t is None:
                continue
            trs = list(t.iter("TR"))
            body = [tr for tr in trs[1:] if len(cells(tr)) >= 2]
            if not blk and word == "전기" and old_cur and body:

                o_rows, o_tot, n_tot = old_cur
                if o_tot is not None and abs(o_tot - n_tot) >= 1:
                    parent = self._parent(t, body[0])
                    pos = list(parent).index(body[0])
                    for tr in body:
                        p2 = self._parent(t, tr)
                        if p2 is not None:
                            p2.remove(tr)
                    for k, tr in enumerate(o_rows):
                        parent.insert(pos + k, tr)
                    hc = cells(trs[0])
                    if len(hc) == 3 and re.sub(r"\s", "", text(hc[2])) == "당기":
                        set_cell(hc[2], "전기")
                    self.issues.append(f"[확인] 특수관계자 거래 <전기> 표: 조서 전기 블록이 비어 직전 보고서에서 이어진 <당기> 값을 옮김 - 전기 금액 확인")
                continue
            if not blk:
                continue
            rows, total = blk
            if word == "당기":
                tt0 = next((tr for tr in reversed(body) if re.sub(r"\s", "", text(cells(tr)[0])) in ("합계", "계")), None)
                o_tot = parse_num(text(cells(tt0)[-1])) if tt0 is not None else None
                old_cur = ([copy.deepcopy(tr) for tr in body], o_tot, Decimal(str(round(total))))
            first = next((tr for tr in body if len(cells(tr)) == 3 and parse_num(text(cells(tr)[2])) is not None), None)
            tot_tr = next((tr for tr in reversed(body) if re.sub(r"\s", "", text(cells(tr)[0])) in ("합계", "계")), None)
            if (first is None or tot_tr is None) and tpl:
                first, tot_tr = tpl
            if first is None or tot_tr is None or not body:
                continue
            tpl = (copy.deepcopy(first), copy.deepcopy(tot_tr))
            parent = self._parent(t, body[0])
            pos = list(parent).index(body[0])
            for tr in body:
                p2 = self._parent(t, tr)
                if p2 is not None:
                    p2.remove(tr)
            groups = []
            for pa, it, v in rows:
                if groups and groups[-1][0] == pa:
                    groups[-1][1].append((it, v))
                else:
                    groups.append((pa, [(it, v)]))
            new = []
            for pa, items in groups:
                for k, (it, v) in enumerate(items):
                    tr = copy.deepcopy(tpl[0])
                    cs = cells(tr)
                    if k == 0:
                        if len(items) > 1:
                            cs[0].set("ROWSPAN", str(len(items)))
                        elif "ROWSPAN" in cs[0].attrib:
                            del cs[0].attrib["ROWSPAN"]
                        set_cell(cs[0], pa)
                    else:
                        tr.remove(cs[0])
                        cs = cs[1:]
                    set_cell(cs[-2], it)
                    set_cell(cs[-1], fmt_num(Decimal(str(round(v)))))
                    new.append(tr)
            tt = copy.deepcopy(tpl[1])
            set_cell(cells(tt)[-1], fmt_num(Decimal(str(round(total)))))
            new.append(tt)
            for k, tr in enumerate(new):
                parent.insert(pos + k, tr)
            hc = cells(trs[0])
            if word == "전기" and len(hc) == 3 and re.sub(r"\s", "", text(hc[2])) == "당기":
                set_cell(hc[2], "전기")
            self.issues.append(f"[확인] 특수관계자 거래 <{word}> 표를 조서 '{shs[0]}' 천원 블록으로 다시 짬({len(rows)}줄, 합계 {fmt_num(Decimal(str(round(total))))}) - 과목 이름·순서는 직전 날인본 표기로 확인")

    def sce_dup_block(self, tables):
        ""
        if os.environ.get("SPC_EQ_DUP_BLOCK", "1") == "0":
            return
        for t in tables:
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            labs = [re.sub(r"\s|&cr;", "", text(cells(tr)[0])) for tr in trs]
            if any("전기초" in l for l in labs):
                continue
            ks = [n for n, l in enumerate(labs) if "당기초" in l]
            if len(ks) < 2:
                continue
            dt_ = lambda l: (re.search(r"\d{4}\.\d{2}\.\d{2}", l) or [None])[0]
            k1, k2 = ks[0], ks[1]
            if not dt_(labs[k1]) or dt_(labs[k1]) != dt_(labs[k2]):
                continue
            e2 = next((n for n in range(k2 + 1, len(labs)) if "당기말" in labs[n]), None)
            if e2 is None:
                continue
            for tr in trs[k2:e2 + 1]:
                self._parent(t, tr).remove(tr)
            self.issues.append(f"[정리] 자본변동표 같은 당기초({dt_(labs[k1])}) 둘째 묶음 {e2 - k2 + 1}줄 뺌(첫 기 한 묶음)")

    def _base_re_kids(self):
        ""
        try:
            _, br = load_dsd(self.prior_path)
        except Exception:
            return []
        for x in br.iter("TABLE"):
            trs = [tr for tr in x.iter("TR") if cells(tr)]
            labs = [text(cells(tr)[0]).strip() for tr in trs]
            if not any(re.match(r"^(Ⅰ|I)\.\s*(미처분이익잉여금|미처리결손금)", l) for l in labs[:4]):
                continue
            k2 = next((n for n, l in enumerate(labs) if re.match(r"^(Ⅱ|II)\.", l)), None)
            out = []
            for l in labs[k2 + 1:] if k2 is not None else []:
                if not re.match(r"^\d+\.", l):
                    break
                out.append(l)
            return out
        return []

    def equity_ni_name(self, tables):
        ""
        if os.environ.get("SPC_EQ_NI_NAME", "1") == "0" or self.base_equity is None:
            return
        RX = re.compile(r"^(\s*\d+\.\s*)((?:당기|반기|분기)\s*순\s*(?:이익|손실|손익)(?:\s*\(\s*(?:손실|이익)\s*\))?)\s*$")
        base = [RX.match(text(cells(tr)[0])) for tr in self.base_equity.iter("TR") if cells(tr)]
        bn = {re.sub(r"\s", "", m.group(2)) for m in base if m}
        if len(bn) != 1 or not re.search(r"순손익$", next(iter(bn))):
            return
        want = next(m.group(2).strip() for m in base if m)
        for t in tables:
            g = grid(t)
            if not g or not self._is_equity(g):
                continue
            n = 0
            for tr, row in g:
                c0 = row[0][0]
                m = RX.match(text(c0))
                if m and re.sub(r"\s", "", m.group(2)) != re.sub(r"\s", "", want) and re.search(r"(당기|반기|분기)", want[:2]) and m.group(2).strip()[:2] == want[:2]:
                    set_cell(c0, m.group(1) + want)
                    n += 1
            if n:
                self.issues.append(f"[정리] 자본변동표 순손익 줄 이름 {n}개를 직전 보고서 이름 '{want}'로")
            break

    def rebuild_equity(self, tables):
        ""
        if not self.sibling or os.environ.get("SPC_EQ_DIAG", "1") == "0":
            return self._rebuild_equity_core(tables)
        n0 = len(self.issues)
        eqs = [i + 1 for i, x in enumerate(tables) if grid(x) and self._is_equity(grid(x))]
        try:
            sheets = ", ".join(self.pool.wb.sheetnames)[:200]
        except Exception:
            sheets = "?"
        src_ = getattr(self, "src_a", None)
        self._eq_diag = []
        try:
            r = self._rebuild_equity_core(tables)
        except Exception as e:
            self.issues.insert(0, f"[진단] 자본변동표 다시 짜기 오류: {type(e).__name__} {str(e)[:120]}")
            raise
        new = [x for x in self.issues[n0:] if "자본변동" in x]
        done = getattr(self, "_eq_wp", False)
        cand_ = []
        for i_, x_ in enumerate(tables):
            g_ = grid(x_)
            if not g_:
                continue
            hd_ = " ".join(re.sub(r"\s|&cr;", "", text(c)) for tr_, row_ in g_[:2] for c, a, b in row_)
            if "자본금" in hd_ and len(g_) >= 4:
                cand_.append(f"표{i_ + 1}({'자변' if self._is_equity(g_) else '아님'}: " + "/".join(re.sub(r"\s|&cr;", "", row_label(row_, 1))[:12] for tr_, row_ in g_[1:5]) + ")")
        self.issues.insert(1 if False else 0, f"[진단] 자본금 머리 표: {'; '.join(cand_[:6]) or '없음'}")
        self.issues.insert(0, f"[진단] 자본변동표: 들어감 · 다시 짬 {'예' if done else '아니오'} · 자본변동표로 본 서식 표 {eqs or '없음'} · 표준 A 시트 [{sheets}] · "
                              f"작성자 원본 A {os.path.basename(str(src_)) if src_ else '없음'}({'있음' if src_ and os.path.exists(src_) else '파일 없음'}) · 나온 곳 {self._eq_diag[-1] if self._eq_diag else '끝까지'}"
                              + (f" · 남긴 줄 {len(new)}" if new else ""))
        return r

    def _rebuild_equity_core(self, tables):
        ""
        wb_ = self.pool.wb
        sn_ = "자변" if "자변" in wb_.sheetnames else None
        def _find_ce(w_):
            def _ce(w):
                if re.match(r"^\s*CE\b", w.title, re.I):
                    return True
                return any(isinstance(v, str) and "자본변동표" in re.sub(r"\s", "", v) for r in w.iter_rows(max_row=5, max_col=8, values_only=True) for v in r)
            return next((w.title for w in w_.worksheets if _ce(w)), None)
        if sn_ is None and self.sibling and os.environ.get("SPC_EQ_CE_SHEET", "1") != "0":
            sn_ = _find_ce(wb_)
            src_ = getattr(self, "src_a", None)
            if sn_ is None and src_ and os.path.exists(src_) and os.environ.get("SPC_EQ_SRC_A", "1") != "0":
                try:
                    import convert_A as _ca
                    w2 = openpyxl.load_workbook(_ca.as_xlsx(src_), data_only=True)
                    s2 = "자변" if "자변" in w2.sheetnames else _find_ce(w2)
                    if s2:
                        wb_, sn_ = w2, s2
                except Exception as e:
                    self.issues.append(f"[확인] 자본변동표: 작성자 원본 A 열기 실패 - {str(e)[:80]}")
        if False and sn_ is None and self.sibling and os.environ.get("SPC_EQ_CE_SHEET", "1") != "0":
            def _ce(w):
                if re.match(r"^\s*CE\b", w.title, re.I):
                    return True
                return any(isinstance(v, str) and "자본변동표" in re.sub(r"\s", "", v) for r in w.iter_rows(max_row=5, max_col=8, values_only=True) for v in r)
            sn_ = next((w.title for w in self.pool.wb.worksheets if _ce(w)), None)
        ce_ = sn_ is not None and sn_ != "자변"
        why = lambda m: self.issues.append(f"[확인] 자본변동표: 조서 '{sn_}' 시트로 다시 짜지 못함 - {m}") if (ce_ or self.sibling) else None
        if self.sibling and sn_ is None:
            self.issues.append(f"[확인] 자본변동표: 출발 A({os.path.basename(str(getattr(self.pool, 'path', '') or ''))})·작성자 원본 A({os.path.basename(str(getattr(self, 'src_a', '') or '없음'))})에 자본변동표 시트 못 찾음 - 시트: {', '.join(self.pool.wb.sheetnames)[:300]}")
        if not ("_WP" in self.pool.wb.sheetnames or self.sibling) or sn_ is None:
            self._eq_diag = getattr(self, '_eq_diag', []) + ["시트 없음 또는 WP·첫 보고서 아님"]
            return
        ws = wb_[sn_]
        hr = next((r for r in range(1, 20) if any(isinstance(ws.cell(r, c).value, str) and re.sub(r"\s", "", ws.cell(r, c).value) == "총계"
                                                  for c in range(1, 12))), None)
        if hr is None:
            self._eq_diag = getattr(self, '_eq_diag', []) + ["return why(총계 머리 줄 없음)"]
            return why("'총계' 머리 줄 없음")
        hcols = [c for c in range(1, 12) if isinstance(ws.cell(hr, c).value, str) and ws.cell(hr, c).value.strip()]
        lab_c, val_c = hcols[0], hcols[1:]
        body, n1_ = [], 0
        for r in range(hr + 1, ws.max_row + 1):
            if ws.row_dimensions[r].hidden:
                continue
            lab = ws.cell(r, lab_c).value
            if not isinstance(lab, str) or not lab.strip():
                continue
            lab = re.sub(r"\s+", " ", lab.strip())
            if ce_:
                n1_ += lab.startswith("Ⅰ")
                if n1_ >= 2 and lab[:1] in "ⅠⅡⅢ":
                    lab = "ⅣⅤⅥ"["ⅠⅡⅢ".index(lab[0])] + lab[1:]
            vals = [ws.cell(r, c).value for c in val_c]
            body.append((lab, vals))
            if re.match(r"^Ⅵ", lab):
                break
        one_ = (ce_ and n1_ == 1) or (os.environ.get("SPC_EQ_ONE_BLOCK", "1") != "0" and not any(l.startswith(("Ⅳ", "Ⅴ", "Ⅵ")) for l, _ in body)
                                       and sum(1 for l, _ in body if l.startswith("Ⅰ")) == 1)
        if one_:
            k3 = next((k for k, (l, v) in enumerate(body) if l.startswith("Ⅲ")), None)
            if k3 is not None:
                body = [("ⅣⅤⅥ"["ⅠⅡⅢ".index(l[0])] + l[1:] if l[:1] in "ⅠⅡⅢ" else l, v) for l, v in body[:k3 + 1]]
        if len(body) < 4 or not any(l.startswith("Ⅳ") for l, _ in body) or not body[-1][0].startswith("Ⅵ"):
            self._eq_diag = getattr(self, '_eq_diag', []) + ["return why(f묶음 꼴이 아님(줄 len(body)개, 첫 줄 body[0][0]["]
            return why(f"묶음 꼴이 아님(줄 {len(body)}개, 첫 줄 '{body[0][0][:20] if body else ''}')")
        if self.base_equity is not None and os.environ.get("SPC_EQ_PRIOR_ORDER", "1") != "0":
            nm = lambda x: re.sub(r"^\s*\d+\.\s*|\s|&cr;", "", str(x))
            brs_ = [text(cells(tr)[0]) for tr in self.base_equity.iter("TR") if cells(tr)]
            i3_ = next((n for n, l in enumerate(brs_) if "당기초" in l), None)
            i4_ = next((n for n, l in enumerate(brs_) if "당기말" in l), None)
            j1 = next((n for n, (l, v) in enumerate(body) if l.startswith("Ⅰ")), None)
            j3 = next((n for n, (l, v) in enumerate(body) if l.startswith("Ⅲ")), None)
            if None not in (i3_, i4_, j1, j3) and i3_ < i4_ and j1 < j3:
                want = [nm(l) for l in brs_[i3_ + 1:i4_] if re.match(r"^\s*\d+\.", l)]
                pos_ = [n for n in range(j1 + 1, j3) if re.match(r"^\d+\.", body[n][0])]
                items_ = [body[n] for n in pos_]
                if items_ and sorted(nm(l) for l, v in items_) == sorted(want) and [nm(l) for l, v in items_] != want:
                    items_.sort(key=lambda x: want.index(nm(x[0])))
                    for k, (n, (l, v)) in enumerate(zip(pos_, items_)):
                        body[n] = (f"{k + 1}. " + re.sub(r"^\d+\.\s*", "", l), v)
                    self.issues.append("[정리] 자본변동표 전기 묶음 줄 순서를 직전 날인본 당기 묶음 순서로(조서 순서와 다름)")
        if self.sibling and os.environ.get("SPC_EQ_CLASS_ORDER", "0") == "1":
            cls = lambda l: 0 if re.search(r"모집|납입|환매|증자|감자", l) else 1 if "설정조정" in l else 2 if re.search(r"순(이익|손실|손익)", l) else 3 if re.search(r"분배|배당", l) else None
            n_ = 0
            while n_ < len(body):
                if not re.match(r"^\d+\.", body[n_][0]):
                    n_ += 1
                    continue
                m_ = n_
                while m_ < len(body) and re.match(r"^\d+\.", body[m_][0]):
                    m_ += 1
                blk_ = body[n_:m_]
                ks = [cls(l) for l, v in blk_]
                if None not in ks and ks != sorted(ks):
                    srt = [x for _, x in sorted(zip(ks, blk_), key=lambda z: z[0])]
                    body[n_:m_] = [(f"{k + 1}. " + re.sub(r"^\d+\.\s*", "", l), v) for k, (l, v) in enumerate(srt)]
                    self.issues.append("[정리] 자본변동표 변동 줄 순서: 자본거래 → 설정조정금 → 순손익 → 분배(첫 보고서 - 직전 날인본 순서 확인)")
                n_ = m_
        if self.sibling and "_WP" not in self.pool.wb.sheetnames:
            nz = lambda v: isinstance(v, (int, float)) and abs(v) >= 1
            keep = [j for j, c in enumerate(val_c) if any(nz(v[j]) for l, v in body) or re.sub(r"\s", "", str(ws.cell(hr, c).value)) == "총계"]
            val_c = [val_c[j] for j in keep]
            nb, blk = [], []
            def flush():
                blk.sort(key=lambda x: 0 if "자본금" in x[0] else 1)
                nb.extend((f"{k + 1}. " + re.sub(r'^\d+\.\s*', '', l), v) for k, (l, v) in enumerate(blk))
                blk.clear()
            for l, v in body:
                v = [v[j] for j in keep]
                if re.match(r"^\d+\.", l):
                    if any(nz(x) for x in v):
                        if "자본금" in l and nz(v[0]) and v[0] > 0:
                            l = "1. 자본금납입"
                        blk.append((l, v))
                    continue
                flush()
                nb.append((l, v))
            flush()
            body = [(l, v) for l, v in nb]
        if os.environ.get("SPC_EQ_FIRST_CLEAN", "1") != "0":
            nz_ = lambda v: isinstance(v, (int, float)) and abs(v) >= 1
            k4 = next((k for k, (l, v) in enumerate(body) if l.startswith("Ⅳ")), None)
            first_ = str(self.pool.info.get("당기 기수") or "") == "1" or (k4 is not None and not any(nz_(x) for l, v in body[:k4] for x in v))
            if k4 is not None and first_ and not any(nz_(x) for l, v in body[:k4] for x in v):
                fund_ = any("원본" in re.sub(r"\s", "", str(ws.cell(hr, c).value)) for c in val_c)
                nb2, n_ = [], 0
                for l, v in body[k4:]:
                    if re.match(r"^\d+\.", l):
                        if not any(nz_(x) for x in v):
                            continue
                        n_ += 1
                        l2 = re.sub(r"^\d+\.\s*", "", l)
                        if fund_ and n_ == 1 and re.search(r"모집|납입|발행|설정", l2) and not re.search(r"조정|분배|해지", l2):
                            l2 = "원본납입"
                        nb2.append((f"{n_}. {l2}", v))
                    else:
                        nb2.append((l.replace("Ⅳ", "Ⅰ", 1).replace("Ⅴ", "Ⅱ", 1).replace("Ⅵ", "Ⅲ", 1), v))
                body = nb2
                self.issues.append("[정리] 제1기 자본변동표: 조서의 빈 전기 묶음·0인 변동 줄을 빼고 Ⅰ~Ⅲ로 다시 매김" + (", 첫 납입 줄 '원본납입'" if fund_ else ""))
        t = next((t for t in tables if self.sibling and os.environ.get("SPC_EQ_PICK_EQ", "1") != "0" and grid(t) and self._is_equity(grid(t))), None) or \
            next((t for t in tables if (lambda g: g and any(re.sub(r"\s|&cr;", "", text(c)) == "총계" for c, a, b in g[0][1])
                                         and any("자본금" in re.sub(r"\s|&cr;", "", text(c)) or (ce_ and "원본" in re.sub(r"\s|&cr;", "", text(c)))
                                                 for c, a, b in g[0][1]))(grid(t))), None)
        if t is None and os.environ.get("SPC_EQ_TPL_LOOSE", "1") != "0":
            TOT = r"^(총계|합계|계|자본총계)$"
            def _hd(g):
                return [re.sub(r"\s|&cr;", "", text(c)) for tr_, row_ in g[:2] for c, a, b in row_]
            t = next((t for t in tables if grid(t) and self._is_equity(grid(t))), None) or \
                next((t for t in tables if (lambda g: g and any(re.match(TOT, h) for h in _hd(g))
                                             and any("자본금" in h or (ce_ and "원본" in h) for h in _hd(g)))(grid(t))), None)
            if t is not None:
                self.issues.append("[정리] 자본변동표: 서식 표 머리가 '총계' 꼴이 아니어서 자본변동표 꼴(날짜 묶음)로 서식 표를 찾음")
        if t is None:
            self._eq_diag = getattr(self, '_eq_diag', []) + ["return why(서식에 총계·자본금 머리 표 없음)"]
            return why("서식에 '총계'·'자본금' 머리 표 없음")
        if os.environ.get("SPC_EQ_SAMEPER_KEEP", "1") != "0" and not self.sibling and any(re.search(r"전\s*(분|반)\s*기\s*(초|말)", row_label(row, 1)) for tr, row in grid(t)):

            self.issues.append("[확인] 자본변동표: 직전 보고서가 전년 같은 기간(전분기·전반기) 꼴이라 조서 자변 시트로 다시 짜지 않고 직전 날인본 표를 굴림 - 당기 변동 줄 확인")
            self._eq_diag = getattr(self, '_eq_diag', []) + ["전년 같은 기간 꼴(SAMEPER)"]
            return
        trs = list(t.iter("TR"))
        if len(trs) < 4:
            self._eq_diag = getattr(self, '_eq_diag', []) + ["return why(f서식 표 줄 len(trs)개)"]
            return why(f"서식 표 줄 {len(trs)}개")
        if self.sibling:
            self.issues.append(f"[확인] 자본변동표: 조서 '{sn_}' 시트({len(body)}줄)로 서식 표{tables.index(t) + 1}(머리 '{text(cells(trs[0])[0])[:10]}…')를 다시 짬 - 줄·열 확인")
        head_tr = trs[0]
        sec_tr = next((tr for tr in trs[1:] if re.match(r"^\s*(I|Ⅰ)", text(cells(tr)[0]))), trs[1])
        mid_tr = next((tr for tr in trs[1:] if "변" in text(cells(tr)[0]) and "내" in text(cells(tr)[0])), trs[2])
        item_tr = next((tr for tr in trs[1:] if re.match(r"^\s*\d+\.", text(cells(tr)[0]))), trs[3])
        if mid_tr is item_tr:
            mid_tr = copy.deepcopy(item_tr)
        prev_hd = [text(c).strip() for c in cells(head_tr)][1:]
        keep_hd = False
        if not self.sibling and os.environ.get("SPC_EQ_KEEP_COLS", "1") != "0" and 2 <= len(prev_hd) < len(val_c):

            nz_ = [j for j in range(len(val_c)) if any(j < len(v) and isinstance(v[j], (int, float)) and round(v[j]) for l, v in body)]
            if len(nz_) == len(prev_hd):
                body = [(l, [v[j] for j in nz_]) for l, v in body]
                val_c, keep_hd = [val_c[j] for j in nz_], True
        n = len(val_c)

        def fit(tr, k):
            cs = cells(tr)
            while len(cs) - 1 < k:
                src = cs[-2] if len(cs) >= 3 else cs[-1]
                new = copy.deepcopy(src)
                tr.insert(list(tr).index(src) + 1, new)
                cs = cells(tr)
            for extra in cs[k + 1:]:
                tr.remove(extra)
            return cells(tr)

        new_head = copy.deepcopy(head_tr)
        hc = fit(new_head, n)
        for j, c in enumerate([] if keep_hd else val_c):
            set_cell(hc[j + 1], re.sub(r"\s+", " ", str(ws.cell(hr, c).value).strip()))
        rows = [new_head]
        for lab, vals in body:
            tpl = sec_tr if re.match(r"^[ⅠⅡⅢⅣⅤⅥ]\.\s*\d{4}", lab) else mid_tr if "변" in lab and "내" in lab else item_tr
            tr = copy.deepcopy(tpl)
            cs = fit(tr, n)
            set_cell(cs[0], lab)
            for j, v in enumerate(vals):
                set_cell(cs[j + 1], "" if tpl is mid_tr else fmt_num(Decimal(str(round(v)))) if isinstance(v, (int, float)) else "-")
            rows.append(tr)
        parent = self._parent(t, trs[0])
        if parent is None:
            self._eq_diag = getattr(self, '_eq_diag', []) + ["서식 표 부모 못 찾음(_parent None)"]
            return
        for tr in trs:
            p_ = self._parent(t, tr)
            if p_ is not None:
                p_.remove(tr)
        for tr in rows:
            parent.append(tr)
        self._eq_wp = True
        self._eq_tab = id(t)
        self.issues.append(f"[정리] 자본변동표를 조서 자본변동표 시트 그대로 다시 짬({len(body)}줄·{n}열) - 줄 이름 확인")

    @staticmethod
    def _dec_ref(c, row, pcs):
        ""
        if re.search(r"\.\d+\)?$", text(c).strip()):
            return text(c)
        if os.environ.get("SPC_NAV_DEC", "1") != "0" and row and re.search(r"기준\s*가격|좌\s*당", text(row[0][0])):
            return "0.00"
        if pcs:
            a0 = next((a for c2, a, b in row if c2 is c), None)
            if a0 is not None and pcs[0][0] <= a0 <= pcs[0][1]:
                return next((text(c2) for c2, a2, b2 in row if pcs[1][0] <= a2 <= pcs[1][1] and a2 - pcs[1][0] == a0 - pcs[0][0]), "")
        return ""

    def copy_note_blocks(self, tables):
        ""
        if "_WP" not in self.pool.wb.sheetnames and not os.environ.get("SPC_NOTE_COPY") and not os.environ.get("SPC_BLOCK_SRC"):
            return
        blocks = (self._note_blocks() + self._note_blocks("자변")) if "_WP" in self.pool.wb.sheetnames else self._note_blocks(None)
        sub_ids = set()
        if "_WP" in self.pool.wb.sheetnames and os.environ.get("SPC_NOTE_SUBSHEETS", "1") != "0":
            for n_ in self.pool.wb.sheetnames:
                if n_ != "주석" and re.search(r"주\s*석", n_) and not re.search(r"공시|checklist", n_, re.I):
                    sb_ = self._note_blocks(n_)
                    sub_ids |= {id(r_) for h_, r_ in sb_}
                    blocks += sb_
        if not blocks:
            return
        stmt = set()
        for sh in ("BS", "IS", "CF"):
            try:
                x = self._statement_table(tables, sh)
            except Exception:
                x = None
            if x is not None:
                stmt.add(id(x))
        n_tab = n_cell = 0
        all_blocks_ = blocks
        for ti_, t in enumerate(tables):
            blocks = all_blocks_
            if id(t) in stmt:
                continue
            if id(t) in self.frozen and os.environ.get("SPC_NOTE_SKIP_FROZEN", "1") != "0":
                continue
            g = grid(t)
            if len(g) < 3:
                continue
            if os.environ.get("SPC_CAPINT_SUB", "1") != "0" and sub_ids and any("자본화한금융비용" in re.sub(r"\s", "", text(row[0][0])) for tr, row in g if row):
                sb_only = [x for x in all_blocks_ if id(x[1]) in sub_ids]
                if sb_only:
                    blocks = sb_only
                    self.issues.append(f"[셋팅] 표{ti_} 금융비용 자본화 - '건중 주석' 등 계정 주석 시트 블록만 씀")
            try:
                unit_ = table_unit(tables, ti_)
            except Exception:
                unit_ = 1
            if not hasattr(self, "_stmt_won"):
                self._stmt_won = {abs(Decimal(str(p_["cur"]))) for p_ in self.pool.pairs if p_.get("sheet") in ("BS", "IS", "CF") and p_.get("cur") and abs(p_["cur"]) >= 1000}
            won = lambda bx, ex: bool(bx) and unit_ == 1000 and (
                (sum(v % 1000 == 0 for v in bx) >= 0.8 * len(bx) and med(bx) > 30 * (med(ex) or 1))
                or (os.environ.get("SPC_WON_BY_STMT", "1") != "0" and not ex and not re.search(r"좌\s*수|기준\s*가격", text(t)) and sum(abs(Decimal(str(v))) in self._stmt_won for v in bx) >= max(2, 0.5 * len(bx))))
            med = lambda xs: sorted(xs)[len(xs) // 2] if xs else 0
            head = [(c, a, b) for c, a, b in g[0][1][1:] if text(c).strip()]
            body = [(tr, row) for tr, row in g[1:] if row and text(row[0][0]).strip()]
            if not head or len(body) < 2:
                continue
            ln_ = lambda x: re.sub(r"주식회사|㈜|\(주\)|\s|\xa0", "", str(x))
            numcells = lambda row: [(c, a, b) for c, a, b in row[1:] if parse_num(text(c)) is not None or not text(c).strip()]
            pos_best = None
            sib_ = self.sibling and os.environ.get("SPC_SIB_BLOCK_SLOTS", "1") != "0"
            pc0_ = period_columns(g) if sib_ else None
            pcol_ = {id(c) for tr, row in g for c, a, b in row if pc0_ and pc0_[1][0] <= a <= pc0_[1][1]}
            slot_ = lambda c: parse_num(text(c)) is not None or (sib_ and text(c).strip() in ("", "-") and id(c) not in pcol_)
            nb = [(tr, row) for tr, row in body if any(slot_(c) for c, a, b in row[1:])]
            for hdr, rows_ in blocks:
                hits, usedk = [], set()
                for tr, row in nb:
                    lab0 = text(row[0][0])
                    nc = [c for c, a, b in row[1:] if slot_(c)]

                    labs_ = [text(c).strip() for c, a, b in row if parse_num(text(c)) is None and text(c).strip()]
                    tries = ([labs_[1]] if len(labs_) >= 2 and os.environ.get("SPC_BLOCK_ACCT", "1") != "0" else []) + [lab0]
                    k = None
                    rt_ = next((Decimal(m_.group(1)) / 100 for c, a, b in row if (m_ := re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*%\s*", text(c)))), None)
                    for lab_ in tries:
                        ks_ = [k for k, (l, nums) in enumerate(rows_) if k not in usedk
                               and (sim(lab_, l) >= 0.85 or ln_(lab_) == ln_(l)) and len(nums) == len(nc)]
                        if len(ks_) > 1 and rt_ is not None and os.environ.get("SPC_BLOCK_RATE_PICK", "1") != "0":

                            kr = [k for k in ks_ if any(isinstance(v, (int, float)) and abs(Decimal(str(v)) - rt_) < Decimal("0.00001") for v in rows_[k][1].values())]
                            if kr:
                                ks_ = kr + [k for k in ks_ if k not in kr]
                        k = ks_[0] if ks_ else None
                        if k is not None:
                            break
                    if k is not None:
                        usedk.add(k)
                        hits.append((row, rows_[k][1]))
                agree = tot_ = 0
                for row, m in hits:
                    nc = [c for c, a, b in row[1:] if slot_(c)]
                    for c, (col, v) in zip(nc, sorted(m.items())):
                        x = parse_num(text(c))
                        if x:
                            tot_ += 1
                            agree += int(abs(x) in (abs(Decimal(str(round(v)))), abs((Decimal(str(v)) / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP"))))
                if nb and len(hits) >= max(2, 0.6 * len(nb)) and ((tot_ and agree >= 0.4 * tot_) or (sib_ and not tot_)) and (pos_best is None or len(hits) > len(pos_best)):
                    pos_best = hits
            if pos_best and not os.environ.get("SPC_NO_POS"):
                n0 = n_cell
                ex = [abs(parse_num(text(c))) for row, m in pos_best for c, a, b in row[1:] if parse_num(text(c))]
                bx = [abs(v) for row, m in pos_best for v in m.values() if v]
                med = lambda xs: sorted(xs)[len(xs) // 2] if xs else 0
                div = 1000 if (ex and bx and med(bx) > 300 * med(ex)) or won(bx, ex) else 1
                pcs = period_columns(g)
                for row, m in pos_best:
                    nc = [(c, a) for c, a, b in row[1:] if slot_(c)]
                    items_ = sorted(m.items())
                    if os.environ.get("SPC_BLOCK_WON_K_PAIR", "1") != "0" and div == 1:

                        dv_ = lambda x: Decimal(str(x))
                        big_ = {c1 for c1, v1 in items_ if v1 and any(c2 != c1 and v2 and abs(dv_(v1) / 1000 - dv_(v2)) <= 1 and abs(dv_(v1)) >= 1000 for c2, v2 in items_)}
                        small_ = {c2 for c1, v1 in items_ if c1 in big_ for c2, v2 in items_ if c2 != c1 and v2 and abs(dv_(v1) / 1000 - dv_(v2)) <= 1}
                        drop_ = big_ if unit_ == 1000 else small_
                        ncur_ = [x for x in nc if not (pcs and pcs[1][0] <= x[1] <= pcs[1][1])]
                        if drop_ and len(items_) - len(drop_) >= len(ncur_) and nc[:len(ncur_)] == ncur_:
                            items_ = [x for x in items_ if x[0] not in drop_]
                    for (c, a), (col, v) in zip(nc, items_):
                        if pcs and pcs[1][0] <= a <= pcs[1][1]:
                            continue
                        if not pcs and text(c).strip():
                            continue
                        new = fmt_num((Decimal(str(v)) / div).quantize(Decimal(1), rounding="ROUND_HALF_UP"))
                        if div == 1:
                            new = fmt_dec(Decimal(str(v)), self._dec_ref(c, row, pcs))
                        if new != text(c).strip():
                            set_cell(c, new)
                            n_cell += 1
                if n_cell > n0:
                    n_tab += 1
                    continue
            best, quals = None, []
            head2 = None
            if len(g) > 2 and all(parse_num(text(c)) is None for c, a, b in g[1][1]) and len([1 for c, a, b in g[1][1] if text(c).strip()]) > len(head):
                head2 = [(c, a, b) for c, a, b in g[1][1] if text(c).strip()]
                body = [(tr, row) for tr, row in body if tr is not g[1][0]]
            for hdr, rows_ in blocks:
                lab = [norm_label(l) for l, _ in rows_]
                hit = sum(1 for tr, row in body if any(sim(text(row[0][0]), l) >= 0.85 for l, _ in rows_))
                hm = {}
                for c, a, b in head:
                    m = max(((sim(text(c), h), col) for col, h in hdr), default=(0, None))
                    if m[0] >= 0.85:
                        hm[(a, b)] = m[1]
                if len(hm) != len(head) and head2:
                    hm, seen_n = {}, {}
                    for c, a, b in head2:
                        nm_ = norm_label(text(c))
                        k = seen_n.get(nm_, 0)
                        cols = [col for col, h in hdr if sim(text(c), h) >= 0.85]
                        if k < len(cols):
                            hm[(a, b)] = cols[k]
                        seen_n[nm_] = k + 1
                    if len(hm) == len(head2):
                        head = head2
                if hit >= max(2, 0.75 * len(body)) and len(hm) == len(head):
                    sc = hit + len(hm)
                    quals.append((sc, rows_, hm))
                    if best is None or sc > best[0]:
                        best = (sc, rows_, hm)
            if best and len(quals) >= 2 and os.environ.get("SPC_NOTE_PICK_BS", "1") != "0":
                accts = [(norm_label(p_["label"]), Decimal(str(p_["cur"]))) for p_ in self.pool.pairs if p_.get("sheet") in ("BS", "IS") and p_.get("cur")]
                def _fs(rows__):
                    n_ = 0
                    for l, nums_ in rows__:
                        cs_ = [v for a_, v in accts if a_ and a_ == norm_label(l)]
                        if cs_ and any(abs(Decimal(str(x))) in {abs(v) for v in cs_} | {abs((v / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP")) for v in cs_} for x in nums_.values() if x):
                            n_ += 1
                    return n_
                sc_ = [(_fs(q[1]), q[0], k) for k, q in enumerate(quals)]
                top = max(sc_)
                if top[0] > _fs(best[1]):
                    self.issues.append(f"[확인] 표{ti_} 조서 블록이 둘 이상 맞음 - 재무제표 금액과 맞는 칸이 많은 블록으로 채움(조서 '주석' 시트가 지난 기 값일 수 있음)")
                    best = quals[top[2]]
            if best and os.environ.get("SPC_CAPINT_SUB", "1") != "0" and any("자본화한금융비용" in re.sub(r"\s", "", text(row[0][0])) for tr, row in body):

                if any(id(rows_) in sub_ids and rows_ and all(len(nums) == 1 for l, nums in rows_) for hdr, rows_ in blocks):
                    self.issues.append(f"[셋팅] 표{ti_} 금융비용 자본화 - '건중 주석' 시트 값으로 채움('주석' 시트 블록 안 씀)")
                    best = None
            if not best and os.environ.get("SPC_NOTE_ONECOL", "1") != "0":
                pcs1 = period_columns(g)
                if not pcs1 and blocks is not all_blocks_:
                    cur1_ = next(((a, b) for tr, row in g[:2] for c, a, b in row[1:] if CUR.search(text(c)) and not PRE.search(text(c))), None)
                    if cur1_:
                        pcs1 = (cur1_, cur1_)
                one = None
                for hdr, rows_ in blocks:
                    if id(rows_) not in sub_ids or not rows_ or any(len(nums) != 1 for l, nums in rows_) or len({c for l, nums in rows_ for c in nums}) != 1:
                        continue
                    hit = sum(1 for tr, row in body if any(sim(text(row[0][0]), l) >= 0.9 for l, _ in rows_))
                    if pcs1 and hit >= max(2, 0.75 * len(body)) and (one is None or hit > one[0]):
                        one = (hit, rows_)
                if one:
                    (ca1, cb1), _ = pcs1
                    n0 = n_cell
                    ex1 = [abs(parse_num(text(c))) for tr, row in body for c, a, b in row[1:] if parse_num(text(c))]
                    bx1 = [abs(Decimal(str(v))) for l, nums in one[1] for v in nums.values() if v]
                    div1 = 1000 if (ex1 and bx1 and med(bx1) > 300 * med(ex1)) or won(bx1, ex1) else 1
                    for tr, row in body:
                        k_ = max(((sim(text(row[0][0]), l), k) for k, (l, _) in enumerate(one[1])), default=(0, None))
                        if k_[0] < 0.9:
                            continue
                        v_ = next(iter(one[1][k_[1]][1].values()))
                        cs = [c for c, a, b in row[1:] if ca1 <= a <= cb1]
                        capov_ = blocks is not all_blocks_
                        if len(cs) == 1 and (text(cs[0]).strip() == "" or capov_):
                            set_cell(cs[0], fmt_num((Decimal(str(v_)) / div1).quantize(Decimal(1), rounding="ROUND_HALF_UP")) if v_ else "-")
                            n_cell += 1
                    if n_cell > n0:
                        n_tab += 1
                        self.issues.append(f"[확인] 표{ti_} 당기 칸을 조서 작업 시트의 한 열 블록(금액)에서 채움 - 단위·기간 확인")
            if not best:
                continue
            _, rows_, hm = best
            miss = {col for l, nums in rows_ for col, v in nums.items() if v and col not in hm.values()}
            bh = next((h for h, r_ in blocks if r_ is rows_), [])
            mnames = sorted({h for col, h in bh if col in miss and not re.search(r"당|전기|제\s*\d+|기말|기초|반기|분기", str(h))})
            if mnames:
                self.issues.append(f"[확인] 표{ti_} 조서 블록에 값이 있는 열 {', '.join(mnames)}이(가) 보고서 표에 없음 - 표 열 구성 확인(작성자가 열을 바꿨을 수 있음)")
            ex = [abs(parse_num(text(c))) for tr, row in body for c, a, b in row[1:] if parse_num(text(c))]
            bx = [abs(v) for l, nums in rows_ for v in nums.values() if v]
            med = lambda xs: sorted(xs)[len(xs) // 2] if xs else 0
            div = 1000 if (ex and bx and med(bx) > 300 * med(ex)) or won(bx, ex) else 1
            if div == 1 and unit_ == 1000 and ex and bx and os.environ.get("SPC_BLOCK_KDIV_MATCH", "1") != "0":

                exs = set(ex)
                k_m = sum(1 for v in bx if any(abs(Decimal(str(v)) / 1000 - x) <= 1 for x in exs))
                e_m = sum(1 for v in bx if Decimal(str(v)) in exs)
                if k_m >= 2 and k_m > e_m:
                    div = 1000
            used = set()
            pcs_ = period_columns(g) if os.environ.get("SPC_BLOCK_PREV_KEEP", "1") != "0" else None
            for tr, row in body:
                labs_ = [text(c).strip() for c, a, b in row if parse_num(text(c)) is None and text(c).strip()]
                rl_ = labs_[1] if len(labs_) >= 2 and os.environ.get("SPC_BLOCK_ACCT", "1") != "0" else text(row[0][0])
                if os.environ.get("SPC_BLOCK_TIE_FIRST", "1") != "0":

                    rt_ = next((Decimal(m_.group(1)) / 100 for c, a, b in row if (m_ := re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*%\s*", text(c)))), None)
                    rm_ = lambda k: 1 if rt_ is not None and any(isinstance(v, (int, float)) and abs(Decimal(str(v)) - rt_) < Decimal("0.00001") for v in rows_[k][1].values()) else 0
                    pick = lambda lab: max(((sim(lab, l), rm_(k), -k) for k, (l, _) in enumerate(rows_) if k not in used), default=(0, 0, None))
                    c_ = pick(rl_)
                    if rl_ != text(row[0][0]) and c_[0] < 0.65:
                        c_ = pick(text(row[0][0]))
                    cand = (c_[0], -c_[2] if c_[2] is not None else None)
                else:
                    cand = max(((sim(rl_, l), k) for k, (l, _) in enumerate(rows_) if k not in used), default=(0, None))
                    if rl_ != text(row[0][0]) and cand[0] < 0.65:
                        cand = max(((sim(text(row[0][0]), l), k) for k, (l, _) in enumerate(rows_) if k not in used), default=(0, None))
                if cand[0] < 0.65:
                    continue
                used.add(cand[1])
                nums = rows_[cand[1]][1]
                col_used_ = set()
                for c, a, b in row[1:]:
                    col = next((v for (ha, hb), v in hm.items() if ha <= a <= hb), None)
                    if col is None or col not in nums:
                        continue
                    if col in col_used_ and os.environ.get("SPC_BLOCK_COL_ONCE", "1") != "0":
                        continue
                    col_used_.add(col)
                    if pcs_ and pcs_[1][0] <= a <= pcs_[1][1] and pcs_[1][0] > pcs_[0][1]:
                        continue
                    cur = text(c).strip()
                    if cur and parse_num(cur) is None:
                        continue
                    if cur not in ("", "-") and "_WP" not in self.pool.wb.sheetnames and os.environ.get("SPC_BLOCK_SRC") \
                            and os.environ.get("SPC_BLOCK_SRC_FILL_ONLY", "1") != "0":
                        continue
                    new = fmt_num((Decimal(str(nums[col])) / div).quantize(Decimal(1), rounding="ROUND_HALF_UP"))
                    if div == 1:
                        new = fmt_dec(Decimal(str(nums[col])), self._dec_ref(c, row, pcs_))
                    if new != cur:
                        set_cell(c, new)
                        n_cell += 1
            n_tab += 1
        if n_tab:
            self.issues.append(f"[정리] 조서 주석 시트에서 주석 표 {n_tab}개·{n_cell}칸을 그대로 옮김")

    def cf_cash_totals(self, tables):
        ""
        t = self._statement_table(tables, "CF")
        if t is None:
            return
        g = grid(t)
        pc = period_columns(g)
        if not pc:
            return
        (ca, cb), _ = pc
        for key in ("현금의증감", "기초의현금", "기말의현금"):
            a = [p for p in self.pool.pairs if p["sheet"] == "CF" and key in re.sub(r"\s", "", p["label"])][:1]
            row = next((row for tr, row in g if key in re.sub(r"\s", "", row_label(row, ca))), None)
            if len(a) != 1 or row is None:
                continue
            c = next((c for c, x, y in row if ca <= x <= cb and parse_num(text(c)) is not None), None)
            if c is not None and parse_num(text(c)) != Decimal(str(a[0]["cur"] or 0)):
                set_cell(c, fmt_num(Decimal(str(a[0]["cur"] or 0))))

    def net_expense_refunds(self, tables):
        ""
        t = self._statement_table(tables, "CF")
        if t is None or "분개" not in self.pool.wb.sheetnames:
            return
        etc = [p for p in self.pool.pairs if p["sheet"] == "CF" and "기타" in p["label"] and p["cur"]
               and (p["sheet"], p["row"]) not in self.consumed and p["col"] == 0]
        if not etc:
            return
        ws, n = self.pool.wb["분개"], self.pool.info.get("당기 기수")
        ref = {}
        for r in ws.iter_rows(min_row=7, values_only=True):
            if r[0] != n or not isinstance(r[2], int) or not isinstance(r[6], int):
                continue
            if re.search(r"예금|현금", str(r[3])) and 600 <= r[6] < 700 and isinstance(r[8], (int, float)):
                ref[str(r[7])] = ref.get(str(r[7]), 0) + D(r[8])
        g = grid(t)
        pc = period_columns(g)
        if not pc:
            return
        (ca, cb), _ = pc
        cur_cell = lambda row: next((c for c, a, b in row if ca <= a <= cb and parse_num(text(c)) is not None), None)
        for p in etc:
            hit = [(k, v) for k, v in ref.items() if v == p["cur"]]
            if len(hit) != 1:
                self.issues.append(f"[확인] 현금흐름표 A '{p['label']}' {fmt_num(p['cur'])}이 보고서에 행이 없음")
                continue
            name, amt = hit[0]
            rows = [(k, row) for k, (tr, row) in enumerate(g) if sim(name, row_label(row, ca)) >= 0.85]
            inflow = next((row for tr, row in g if "현금유입액" in re.sub(r"\s", "", row_label(row, ca)) and "영업" in row_label(row, ca)), None)
            outflow = next((row for tr, row in g if "현금유출액" in re.sub(r"\s", "", row_label(row, ca)) and "영업" in row_label(row, ca)), None)
            if len(rows) != 1 or inflow is None or outflow is None:
                self.issues.append(f"[확인] 현금흐름표 A '{p['label']}' {fmt_num(p['cur'])}(={name} 환급) 상계할 행을 못 찾음")
                continue
            for row in (rows[0][1], inflow, outflow):
                c = cur_cell(row)
                if c is not None:
                    set_cell(c, fmt_num(parse_num(text(c)) - amt))
            self.issues.append(f"[정리] 현금흐름표 {name} 환급 {fmt_num(amt)}(A '기타' 유입)을 {name} 유출에서 상계")

    def _statement_tables(self, tables, sheet):
        want = {"BS": ("자산총계", "부채(와|및)자본총계"), "IS": ("영업비용", "(당기|반기|분기)순"),
                "CF": ("영업활동으로인한현금흐름", "기말의현금")}[sheet]
        if os.environ.get("SPC_FUND_KIND", "1") != "0" and getattr(self, "sibling", False):
            want = {"BS": want, "IS": ("(영업|운용)비용", "(당기|반기|분기)순"), "CF": ("(영업활동으로인한|자산운용활동)현금흐름", "기말의현금")}.get(sheet, want)
        return [t for t in tables if all(re.search(w, re.sub(r"\s", "", text(t))) for w in want) and len(list(t.iter("TR"))) > 8]

    def _statement_table(self, tables, sheet):
        want = {"BS": ("자산총계", "부채(와|및)자본총계"), "IS": ("영업비용", "(당기|반기|분기)순"),
                "CF": ("영업활동으로인한현금흐름", "기말의현금")}[sheet]
        if os.environ.get("SPC_FUND_KIND", "1") != "0" and getattr(self, "sibling", False):
            want = {"BS": want, "IS": ("(영업|운용)비용", "(당기|반기|분기)순"), "CF": ("(영업활동으로인한|자산운용활동)현금흐름", "기말의현금")}.get(sheet, want)
        for t in tables:
            s = re.sub(r"\s", "", text(t))
            if all(re.search(w, s) for w in want) and len(list(t.iter("TR"))) > 8:
                return t
        if sheet in (("IS", "CF") if os.environ.get("SPC_FUND_KIND_FB_IS") == "1" else ("CF",)) and not getattr(self, "sibling", False) and os.environ.get("SPC_FUND_KIND_FB", "1") != "0":

            w2 = {"IS": ("운용비용", "(당기|반기|분기)순"), "CF": ("자산운용활동현금흐름", "기말의현금")}[sheet]
            for t in tables:
                s = re.sub(r"\s", "", text(t))
                if all(re.search(w, s) for w in w2) and len(list(t.iter("TR"))) > 8:
                    return t
        return None

    def _section_of(self, sheet, row):
        ws = self.pool.wb[sheet]
        for r in range(row, 0, -1):
            b = ws.cell(r, 2).value
            if isinstance(b, str) and re.match(r"^[ⅠⅡⅢⅣⅤⅥⅦⅧ]\.?$", b.strip()):
                return str(ws.cell(r, 3).value or "")
        return ""

    def _section_end(self, g, sec):
        ""
        start, last = None, None
        for k, (tr, row) in enumerate(g):
            lab = row_label(row, 99).strip()
            if start is None:
                if ROMAN_HEAD.match(lab) and sec and norm_label(sec) == norm_label(lab):
                    start = last = k
                continue
            if re.match(r"^\d+\.", lab):
                last = k
            else:
                break
        return last

    def _table_of(self, tr):
        for t in self.root.iter("TABLE"):
            if any(x is tr for x in t.iter("TR")):
                return t
        return None

    def add_prior_marker_tables(self):
        ""
        if os.environ.get("SPC_PRIOR_MARKER_TABLE", "1") == "0" or self.sibling or not getattr(self, "prior_path", None):
            return
        MK = lambda t: (lambda r: r[0] if len(r) == 1 and r[0] else None)([[re.sub(r"\s", "", text(c)) for c in cells(tr)] for tr in t.iter("TR") if cells(tr)])
        isk = lambda t, w: bool(MK(t)) and bool(re.fullmatch(rf"<{w[0]}(반|분)?기>", MK(t)[0]))
        hdr = lambda t: tuple(re.sub(r"\s|&cr;", "", text(c)) for c in (cells(next((tr for tr in t.iter("TR") if cells(tr)), None)) or []))
        _, base = load_dsd(self.prior_path)
        bt = list(base.iter("TABLE"))
        gt = list(self.root.iter("TABLE"))
        n = 0
        for i in range(len(gt) - 1):
            if not isk(gt[i], "당기") or any(isk(x, "전기") for x in gt[i + 1:i + 4]):
                continue
            h = hdr(gt[i + 1])
            if not h:
                continue
            k = next((j for j in range(len(bt) - 1) if isk(bt[j], "당기") and hdr(bt[j + 1]) == h), None)
            if k is None or any(isk(x, "전기") for x in bt[k + 1:k + 4]):
                continue
            src = bt[k + 1]
            if not any(parse_num(text(c)) not in (None, 0) for tr in src.iter("TR") for c in cells(tr)[1:]):
                continue
            par = self._parent(self.root, gt[i + 1])
            if par is None:
                continue
            pos = list(par).index(gt[i + 1])
            mk = copy.deepcopy(gt[i])
            for c in mk.iter():
                if c.text and "당" in c.text and "기" in c.text and "<" in c.text:
                    c.text = re.sub(r"<\s*당\s*(반|분)?\s*기\s*>", lambda m: f"<전{m.group(1) or ''}기>", c.text)
            par.insert(pos + 1, mk)
            par.insert(pos + 2, copy.deepcopy(src))
            n += 1

        if self.annual is not None and os.environ.get("SPC_PRIOR_MARKER_NOMARK", "1") != "0":
            CAP = lambda t: "자본화한경우" in "".join(hdr(t))
            QW = "분" if re.search(r"분\s*기", " ".join(self.root.itertext())[:3000]) else "반"
            gt = list(self.root.iter("TABLE"))
            for j in range(1, len(gt) - 1):
                mk_ = MK(gt[j + 1])
                if not CAP(gt[j]) or not mk_ or not re.fullmatch(r"<전기>", mk_[0]):
                    continue
                par = self._parent(self.root, gt[j + 1])
                kids = list(par) if par is not None else []
                pm = kids.index(gt[j + 1]) if gt[j + 1] in kids else None
                nxt = kids[pm + 1] if pm is not None and pm + 1 < len(kids) else None
                if nxt is None or nxt.tag != "P" or not re.search(r"없\s*습\s*니\s*다", "".join(nxt.itertext())):
                    continue
                k = next((x for x in bt if CAP(x) and hdr(x) == hdr(gt[j])), None)
                unit_t = next((x for x in reversed(gt[max(0, j - 2):j]) if "단위" in text(x) and len(text(x)) < 40), None)
                if k is None or not any(parse_num(text(c)) not in (None, 0) for tr in k.iter("TR") for c in cells(tr)[1:]):
                    continue
                c0 = next(c for tr in gt[j + 1].iter("TR") for c in cells(tr))
                set_cell(c0, f"<전{QW}기>")
                par.remove(nxt)
                pos = list(par).index(gt[j + 1])
                ins = []
                if unit_t is not None and len(MK(unit_t) or []) == 1:
                    ins.append(copy.deepcopy(unit_t))
                ins.append(copy.deepcopy(k))
                for q, e in enumerate(ins):
                    par.insert(pos + 1 + q, e)
                n += 1
                self.issues.append(f"[정리] 자본화 효과표 '<전기>·없습니다' → '<전{QW}기>' + 기준 보고서 그 표 값(전기 같은 {QW}기) - 확인")
                break
        if n:
            self.issues.append(f"[정리] '<당기>'만 있던 표 {n}개에 '<전기>' 표를 붙임(기준 보고서 당기 값 그대로)")

    def interim_prior_from_annual(self):
        ""
        if os.environ.get("SPC_INTERIM_PRIOR_ANNUAL", "1") == "0" or self.annual is None or self.sibling:
            return
        nz = lambda s_: re.sub(r"\s|&cr;", "", s_ or "")
        hdr = lambda t: tuple(nz(text(c)) for c in (cells(next((tr for tr in t.iter("TR") if cells(tr)), None)) or []))
        labs = lambda t: [nz(text(cells(tr)[0])) for tr in t.iter("TR") if cells(tr)]
        NONE_RE = re.compile(r"(&cr;|\s)*전\s*기\s*중[^.。]{0,40}?변\s*동\s*내\s*역\s*은?\s*없\s*습\s*니\s*다\.?")

        def blocks(root, cur_re, first_re):
            ""
            out = []
            for par in root.iter():
                kids = list(par)
                for i, x in enumerate(kids):
                    if x.tag == "TABLE" or not re.search(cur_re + r"$", nz(text(x))):
                        continue
                    ts = []
                    for y in kids[i + 1:i + 4]:
                        if y.tag != "TABLE":
                            break
                        ts.append(y)
                        if any(re.match(first_re, l) for l in labs(y)):
                            out.append((x, ts, par, kids[kids.index(y) + 1:kids.index(y) + 4]))
                            break
            return out

        ann = {}
        for p_, ts, par, nxt in blocks(self.annual, r"<당기>", r"당기초"):
            h = hdr(ts[-1])
            if h and any(parse_num(text(c)) not in (None, 0) for tr in ts[-1].iter("TR") for c in cells(tr)[1:]):
                pm = next((y for y in nxt if y.tag != "TABLE" and nz(text(y)) == "<전기>"), None)
                ann.setdefault(h, (ts, pm))
        n = 0
        for p_, ts, par, nxt in blocks(self.root, r"<당(분|반)기>", r"당(분|반)기초"):
            h = hdr(ts[-1])
            if h not in ann:
                continue
            nxt_nt = [y for y in nxt if y.tag != "TABLE"]
            pm = next((y for y in nxt[:2] if y.tag != "TABLE" and "<전기>" in nz(text(y))), None)
            if pm is not None:
                k = list(par).index(pm)
                after = list(par)[k + 1:k + 3]
                if any(y.tag == "TABLE" and hdr(y) == h for y in after):
                    continue
                if not NONE_RE.search(text(pm)) and not any(y.tag != "TABLE" and NONE_RE.search(text(y)) for y in after[:1]):
                    continue
                for y in [pm] + [y for y in after[:1] if y.tag != "TABLE"]:
                    for e in y.iter():
                        for at in ("text", "tail"):
                            v = getattr(e, at)
                            if v and NONE_RE.search(v):
                                setattr(e, at, NONE_RE.sub("", v))
                    if y is not pm and not nz(text(y)):
                        par.remove(y)
                pos = list(par).index(pm) + 1
            else:
                src_pm = ann[h][1]
                if src_pm is None:
                    continue
                pm = copy.deepcopy(src_pm)
                pm.tail = None
                pos = list(par).index(ts[-1]) + 1
                par.insert(pos, pm)
                pos += 1
            for t in ann[h][0]:
                c_ = copy.deepcopy(t)
                for tr in c_.iter("TR"):
                    cs = cells(tr)
                    if cs:
                        v = text(cs[0])
                        if re.match(r"^\s*당\s*기", v):
                            set_cell(cs[0], re.sub(r"^(\s*)당(\s*)기", r"\1전\2기", v, count=1))
                par.insert(pos, c_)
                pos += 1
            n += 1
        if n:
            self.issues.append(f"[반기] '<전기>' 증감표 {n}개를 직전 연차 보고서 '<당기>' 증감표로 붙임(전기 = 직전 연차 사업연도)")

    def interim_prior_marker_pit(self):
        ""
        if os.environ.get("SPC_INTERIM_PRIOR_PIT", "1") == "0" or self.annual is None or self.sibling:
            return
        nz = lambda s_: re.sub(r"\s|&cr;", "", s_ or "")
        def MK(t):
            r = [[nz(text(c)) for c in cells(tr)] for tr in t.iter("TR") if cells(tr)]
            if len(r) != 1 or not r[0] or not r[0][0]:
                return None
            if len(r[0]) == 1:
                return r[0][0]
            return r[0][0] if r[0][0].startswith("<") and all(not x or re.fullmatch(r"\(?단위[:：].*", x) for x in r[0][1:]) else None
        hdr = lambda t: tuple(nz(text(c)) for c in (cells(next((tr for tr in t.iter("TR") if cells(tr)), None)) or []))
        labs = lambda t: {nz(text(cells(tr)[0])) for tr in t.iter("TR") if cells(tr)}
        num = lambda t: any(parse_num(text(c)) not in (None, 0) for tr in t.iter("TR") for c in cells(tr)[1:])
        CUR, PRV, ACUR = re.compile(r"<당(분|반)기말>"), re.compile(r"<전기말>"), re.compile(r"<당기말>")
        at = list(self.annual.iter("TABLE"))
        cand = [(k, at[k + 1]) for k in range(len(at) - 1) if MK(at[k]) and ACUR.fullmatch(MK(at[k])) and not MK(at[k + 1]) and num(at[k + 1])]
        used, n = set(), 0
        gt = list(self.root.iter("TABLE"))
        seen = 0
        why = []
        for i in range(len(gt) - 1):
            m0 = MK(gt[i])
            if not m0 or not CUR.fullmatch(m0) or MK(gt[i + 1]):
                continue
            seen += 1
            data = gt[i + 1]
            h = hdr(data)
            if not h:
                why.append(f"표{i} 숫자 표 머리 없음")
                continue
            j = next((k for k in range(i + 2, min(i + 4, len(gt))) if MK(gt[k]) and PRV.fullmatch(MK(gt[k]))), None)
            if j is None:
                why.append(f"표{i} 뒤 '<전기말>' 표지 없음(다음 표지 {[MK(x) for x in gt[i + 2:i + 4]]})")
                continue
            if j + 1 < len(gt) and not MK(gt[j + 1]) and hdr(gt[j + 1]) == h:
                continue
            best = max(((len(labs(t) & labs(data)), k, t) for k, t in cand if k not in used and hdr(t) == h), default=None, key=lambda x: (x[0], -x[1]))
            if not best:
                why.append(f"표{i} 연차 '<당기말>' 짝 없음(머리 {'|'.join(h)[:60]} · 연차 후보 머리 {['|'.join(hdr(t))[:40] for k, t in cand][:4]})")
                continue
            used.add(best[1])
            par = self._parent(self.root, gt[j])
            if par is None:
                why.append(f"표{j} 부모 못 찾음")
                continue
            par.insert(list(par).index(gt[j]) + 1, copy.deepcopy(best[2]))
            n += 1
        mk_g = [MK(t) for t in gt if MK(t) and "말" in MK(t)]
        mk_a = [MK(t) for t in at if MK(t) and "말" in MK(t)]
        p_cur = sum(1 for e in self.root.iter() if e.tag not in ("TABLE", "TR") and CUR.search(nz(e.text or "")))
        if why or (not seen and (mk_g or p_cur)):
            self.issues.append(f"[진단] '<전기말>' 표: 생성 표지 표 {mk_g[:8]} · 문단 속 '<당(분|반)기말>' {p_cur} · 연차 표지 {mk_a[:8]} · 연차 후보 {len(cand)} · " + " / ".join(why[:4]))
        if n:
            self.issues.append(f"[반기] '<전기말>' 숫자 표 {n}개를 직전 연차 보고서 '<당기말>' 표로 붙임(전기말 = 직전 연차말)")

    def re_deficit_sign(self, tables):
        ""
        if os.environ.get("SPC_RE_DEFICIT_SIGN", "1") == "0":
            return
        for t in tables:
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            labs = [re.sub(r"\s|&cr;", "", text(cells(tr)[0])) for tr in trs]
            k1 = next((n for n, l in enumerate(labs[:4]) if re.match(r"^(Ⅰ|I)\.미처리결손금(?!\(미처분)", l)), None)
            if k1 is None:
                continue
            v1 = [parse_num(text(c)) for c in cells(trs[k1])[1:] if parse_num(text(c)) not in (None, 0)]
            if not v1 or not all(v < 0 for v in v1):
                continue
            n = 0
            for tr in trs[1:]:
                for c in cells(tr)[1:]:
                    v = parse_num(text(c))
                    if v not in (None, 0):
                        set_cell(c, fmt_num(-v))
                        n += 1
            if n:
                self.issues.append(f"[이름] 결손금처리계산서 숫자 부호를 결손 양수 관행으로({n}칸)")

    def re_carry_in(self, tables):
        ""
        if os.environ.get("SPC_RE_CARRY_IN", "1") == "0":
            return
        for t in tables:
            trs = [tr for tr in t.iter("TR") if cells(tr)]
            labs = [re.sub(r"\s|&cr;", "", text(cells(tr)[0])) for tr in trs]
            if not any(re.match(r"^(Ⅰ|I)\.(미처분이익잉여금|미처리결손금)", l) for l in labs[:4]):
                continue
            ci = next((n for n, l in enumerate(labs) if re.match(r"^\d+\.전기이월", l)), None)
            ce = next((n for n, l in enumerate(labs) if re.match(r"^(Ⅲ|III)\.차기이월", l)), None)
            if ci is None or ce is None:
                continue
            c_in, c_end = cells(trs[ci]), cells(trs[ce])
            if len(c_in) < 5 or len(c_end) < 5:
                continue
            cur = parse_num(text(c_in[1]))
            prv_end = parse_num(text(c_end[4]))
            if (cur is None or cur == 0) and prv_end not in (None, 0):
                set_cell(c_in[1], fmt_num(prv_end))
                self.issues.append(f"[검산] 처분(처리)계산서 당기 전기이월 = 전기 차기이월 {fmt_num(prv_end)}(비어 있었음)")

    def rebuild_re(self, tables):
        ""
        if "RE" not in self.pool.wb.sheetnames or os.environ.get("SPC_RE_REBUILD", "1") == "0":
            return
        ws = self.pool.wb["RE"]
        title = next((str(ws.cell(r, c).value) for r in range(1, 4) for c in range(1, 4) if isinstance(ws.cell(r, c).value, str) and "계산서" in ws.cell(r, c).value), "")
        title = re.sub(r"\s", "", title)
        if not title:
            return
        t = next((x for x in tables if re.search(r"^\s*(Ⅰ|I)\.\s*(미처분이익잉여금|미처리결손금)", " ".join(text(c) for tr in list(x.iter("TR"))[1:3] for c in cells(tr)[:1]))), None)
        if t is None:
            head_ = " ".join(text(p_) for p_ in list(self.root.iter("P"))[:40])
            if self.sibling and not re.search(r"반\s*기|분\s*기|검토보고서", head_) and "_WP" not in self.pool.wb.sheetnames:
                v1_ = next((ws.cell(r, 6).value for r in range(1, ws.max_row + 1) if str(ws.cell(r, 2).value or "").strip() in ("Ⅰ.", "I.")), None)
                self.issues.append(f"[진단] 처분·결손 표 없음: 서식에 'Ⅰ. 미처분이익잉여금/미처리결손금' 표가 없음 · A RE '{title[:20]}' Ⅰ 당기 {v1_}")
            return
        first = next((text(cells(tr)[0]) for tr in list(t.iter("TR"))[1:4] if re.match(r"^\s*(Ⅰ|I)\.", text(cells(tr)[0]))), "")
        cur_kind = "처리" if re.match(r"^\s*(Ⅰ|I)\.\s*미처리결손금", first) else "처분"
        v1 = next((ws.cell(r, 6).value for r in range(1, ws.max_row + 1) if str(ws.cell(r, 2).value or "").strip() in ("Ⅰ.", "I.")), None)
        if not isinstance(v1, (int, float)) or abs(v1) < 1:
            return
        want = "처리" if v1 < 0 else "처분"
        if cur_kind == want:
            return
        body = []
        for r in range(1, ws.max_row + 1):
            rom, lab = ws.cell(r, 2).value, ws.cell(r, 3).value
            if not isinstance(lab, str) or not lab.strip() or "※" in lab or lab.strip() in ("과          목",):
                continue
            vals = [ws.cell(r, c).value for c in (5, 6, 7, 8)]
            if not any(isinstance(v, (int, float)) for v in vals):
                continue
            lab = lab.strip()
            if want == "처분":
                lab = re.sub(r"^(\d+\.\s*)?전기이월미처분이익잉여금$", r"\1전기이월미처분이익잉여금&cr; (전기이월미처리결손금)", lab)
                lab = re.sub(r"^차기이월미처분이익잉여금$", "차기이월미처분이익잉여금&cr; (차기이월미처리결손금)", lab)
                lab = re.sub(r"^미처분이익잉여금\(미처리결손금\)$", "미처분이익잉여금&cr; (미처리결손금)", lab)
                cv = vals[0] if isinstance(vals[0], (int, float)) else 0
                lab = re.sub(r"당기순손익$", "당기순이익" if cv >= 0 else "당기순손실", lab)
            if want == "처리":
                nl = re.sub(r"\s", "", lab)
                if "당기순손익" in nl and os.environ.get("SPC_RE_LOSS_POS", "1") != "0":
                    lab = re.sub(r"당기순손익$", "당기순손실(이익)", lab)
                    vals = [-v if isinstance(v, (int, float)) else v for v in vals]
                elif "당기순손익" in nl:
                    lab = re.sub(r"당기순손익$", "당기순이익(손실)", lab)
                else:
                    vals = [-v if isinstance(v, (int, float)) else v for v in vals]
                    lab = {"미처분이익잉여금(미처리결손금)": "미처리결손금", "이익잉여금처분액": "결손금처리액",
                           "차기이월미처분이익잉여금": "차기이월미처리결손금"}.get(nl, lab)
                    lab = re.sub(r"^(\d+\.\s*)?전기이월미처분이익잉여금$", r"\1전기이월미처리결손금&cr; (전기이월미처분이익잉여금)", lab)
            body.append(((f"{rom} " if isinstance(rom, str) else "") + lab, vals, isinstance(rom, str)))
        trs = list(t.iter("TR"))
        if os.environ.get("SPC_RE_BASE_CHILD", "1") != "0":

            blabs = [(text(cells(tr)[0]), [parse_num(text(c)) for c in cells(tr)[1:5]]) for tr in trs[1:] if cells(tr)]
            try:
                _, broot_ = load_dsd(self.prior_path)
                bt_ = next((x for x in broot_.iter("TABLE") if re.search(r"^\s*(Ⅰ|I)\.\s*(미처분이익잉여금|미처리결손금)", " ".join(text(c) for tr in list(x.iter("TR"))[1:3] for c in cells(tr)[:1]))), None)
                if bt_ is not None:
                    blabs = [(text(cells(tr)[0]), [parse_num(text(c)) for c in cells(tr)[1:5]]) for tr in list(bt_.iter("TR"))[1:] if cells(tr)]
            except Exception:
                pass
            dual = any("&cr;" in l and re.match(r"^\s*(Ⅰ|Ⅲ)\.", l) for l, _ in blabs)
            k2 = next((n for n, (l, _) in enumerate(blabs) if re.match(r"^\s*(Ⅱ|II)\.", l)), None)
            kids = []
            if k2 is not None:
                for l, v in blabs[k2 + 1:]:
                    if not re.match(r"^\s*\d+\.", l):
                        break
                    kids.append((l, v))
            nb_ = []
            for lab, vals, is_sec in body:
                if dual and is_sec:
                    nl_ = re.sub(r"\s|&cr;", "", lab)
                    D = {"처리": {"Ⅰ.미처리결손금": "Ⅰ. 미처리결손금&cr; (미처분이익잉여금)", "Ⅱ.결손금처리액": "Ⅱ. 결손금처리액&cr; (이익잉여금처분액)",
                                 "Ⅲ.차기이월미처리결손금": "Ⅲ. 차기이월미처리결손금&cr; (차기이월미처분이익잉여금)"},
                         "처분": {}}[want]
                    lab = D.get(nl_, lab)
                nb_.append((lab, vals, is_sec))
                if is_sec and re.match(r"^\s*(Ⅱ|II)\.", lab) and kids and not any(not s_ and body.index((l_, v_, s_)) > body.index(next(x for x in body if x[0] is not None and re.match(r"^\s*(Ⅱ|II)\.", x[0]))) and re.match(r"^\s*\d+\.", l_) for l_, v_, s_ in body if any(re.match(r"^\s*(Ⅲ|III)\.", y[0]) for y in body[body.index((l_, v_, s_)):])):
                    added = 0
                    for kl, kv in kids:
                        bcur = kv[0] if kv and kv[0] is not None else None
                        if bcur is None:
                            continue
                        pv = -bcur if want == "처리" else bcur
                        nb_.append((kl.strip(), [0, None, float(pv), None], False))
                        added += 1
                    if added:
                        self.issues.append(f"[확인] 처분(처리)계산서 Ⅱ 아래 세부 줄 {added}개를 직전 보고서에서 전기 열로 옮김(A RE에 세부 없음)")
            body = nb_
        par = self._parent(t, trs[1])
        sec = next((tr for tr in trs[1:] if re.match(r"^\s*(Ⅰ|Ⅱ|Ⅲ|I)", text(cells(tr)[0]))), trs[1])
        item = next((tr for tr in trs[1:] if re.match(r"^\s*\d+\.", text(cells(tr)[0]))), sec)
        if par is None or len(cells(sec)) < 5 or len(cells(item)) < 5:
            return
        for tr in trs[1:]:
            p_ = self._parent(t, tr)
            if p_ is not None:
                p_.remove(tr)
        for lab, vals, is_sec in body:
            tr = copy.deepcopy(sec if is_sec else item)
            cs = cells(tr)
            set_cell(cs[0], lab)
            for c, v in zip(cs[1:5], vals):
                set_cell(c, "" if v is None else fmt_num(Decimal(str(round(v)))) if isinstance(v, (int, float)) else "")
            par.append(tr)
        old_t, new_t = ("결손금처리계산서", "이익잉여금처분계산서") if want == "처분" else ("이익잉여금처분계산서", "결손금처리계산서")
        for el in self.root.iter():
            if el.text and old_t in el.text:
                el.text = el.text.replace(old_t, new_t)
        self.issues.append(f"[확인] {old_t} → {new_t}(A RE 시트로 다시 짬) - 처분액(배당 등)은 주총 결의 확인")

    def _parent(self, root_el, child):
        for p in root_el.iter():
            if child in list(p):
                return p
        return None

    def roll_text(self):
        g = self.pool.info
        need = ("전기 기수", "당기 기수", "전기초", "전기말", "당기초", "당기말")
        if g.get("당기 기수") == 1 and all(k in g for k in ("당기초", "당기말")) and os.environ.get("SPC_ROLL_FIRST", "1") != "0":
            g = dict(g)
            g.setdefault("전기 기수", 0)
            g.setdefault("전기초", g["당기초"])
            g.setdefault("전기말", g["당기말"])
        if not all(k in g for k in need):
            self.issues.append("[확인] 표준 A 일반사항에서 기수·기간을 못 읽어 문장·머리글을 바꾸지 못함")
            return
        alltext = " ".join(self.root.itertext())
        old = getattr(self, "old_pre", None) or self._old_periods(alltext)
        if not old:
            self.issues.append("[확인] 직전 DSD에서 기수·기간을 못 찾아 문장·머리글을 바꾸지 못함")
            return
        k = lambda d: f"{d.year:04d}년 {d.month:02d}월 {d.day:02d}일"
        dot = lambda d: f"{d.year:04d}.{d.month:02d}.{d.day:02d}"
        rep = {}
        for od, nd in ((old["cs"], g["당기초"]), (old["ce"], g["당기말"]), (old["ps"], g["전기초"]), (old["pe"], g["전기말"])):
            if od is None:
                continue
            rep[k(od)] = k(nd)
            rep[dot(od)] = dot(nd)
        if self.annual is not None and old.get("pe") is not None:
            ce = g["당기말"]
            pe = _comp_end(ce, g)
            oy = old["cs"] - dt.timedelta(days=1)
            for od, nd in ((old["pe"], pe), (oy, g["전기말"])):
                rep[k(od)] = k(nd)
                rep[dot(od)] = dot(nd)
        if self.report_date and old.get("report"):
            rep[k(old["report"])] = k(self.report_date)
        elif old.get("report"):
            if os.environ.get("SPC_REPORT_DATE_BLANK", "1") != "0":
                rep[k(old["report"])] = "○○○○년 ○○월 ○○일"
                self.issues.append(f"[입력] 보고서일: 직전 {k(old['report'])} 대신 '○○○○년 ○○월 ○○일'로 비워 둠 - 입력 필요 (--report-date)")
            else:
                self.issues.append(f"[확인] 보고서일을 받지 않아 직전 보고서일 {k(old['report'])}을 그대로 둠 (--report-date)")
        if old.get("approval") and "당기처분일" in g:
            rep[k(old["approval"])] = k(g["당기처분일"])
        if self.sibling and g.get("회사명"):
            first = next((text(t) for t in self.root.iter("TABLE") if text(t).strip()), "").strip()
            m = re.match(r"^(\S+?)(\s*(유한회사|주식회사))$", first)
            new = re.sub(r"\(유\)$|유한회사$", "", str(g["회사명"]).strip())
            new = re.sub(r"\(주\)$|㈜$|주식회사$", "", new).strip()
            if m:
                rep[m.group(1)] = new
                stem = re.sub(r"\s", "", m.group(1))
                self._name_pat = (re.compile(r"\s*".join(map(re.escape, stem))), new)
                self.issues.append("[입력] 첫 보고서 서식: '재무제표 작성 확인' 서명 문단의 대표이사·본점 주소는 서식 SPC 것 - 이 SPC 값으로 입력")
        DK = re.compile(r"^(\d{4})년 (\d{2})월 (\d{2})일$")
        for o, v in list(rep.items()):
            mo, mv = DK.match(o), DK.match(v)
            if mo:
                u = lambda m: f"{int(m.group(1))}년 {int(m.group(2))}월 {int(m.group(3))}일"
                rep.setdefault(u(mo), u(mv) if mv else v)
        if os.environ.get("SPC_QUAL_CHECK", "1") != "0" and re.search(r"한정\s*의견\s*근거|부적정\s*의견\s*근거|의견\s*거절\s*근거", " ".join(self.root.itertext())):
            self.issues.append("[확인] 감사의견: 직전 보고서가 적정 외 의견(한정 등) - 근거 문단은 직전 문단 그대로(날짜만 굴림). 금액·'당기말 및 전기말' 문형과 의견 종류는 회계사 판단으로 고칠 것")
        if os.environ.get("SPC_DATE_NOSPACE", "1") != "0":
            DK2 = re.compile(r"^(\d{4})년 (\d{1,2})월 (\d{1,2})일$")
            for o, v in list(rep.items()):
                m = DK2.match(o)
                if m:
                    y_, mo_, d_ = m.groups()
                    for alt in (f"{y_}년 {mo_}월{d_}일", f"{y_}년{mo_}월 {d_}일", f"{y_}년{mo_}월{d_}일"):
                        rep.setdefault(alt, v)
        if self.annual is not None and os.environ.get("SPC_INTERIM_PARA", "1") != "0":
            try:
                ann = self._old_periods(" ".join(self.annual.itertext())) or {}
                if ann.get("report"):
                    self._ann_report = ann["report"]
            except Exception:
                pass
        ph = {o: f"\x00{n}\x00" for n, o in enumerate(rep)}
        cn, pn = g["당기 기수"], g["전기 기수"]
        on_c, on_p = old["cn"], old["pn"]

        dy_ = (g["당기말"].year - old["ce"].year) if (self.annual is not None and old.get("ce") and g.get("당기말")) else 0
        def sub(s):
            if not s:
                return s
            prot = []
            if dy_:
                def _yp(m):
                    prot.append(f"{int(m.group(1)) + dy_}{m.group(2)}{int(m.group(3)) + dy_}{m.group(4)}")
                    return f"\x02{len(prot) - 1}\x02"
                s = re.sub(r"(\d{4})(년과\s*)(\d{4})(년(?:\s*\d{1,2}\s*월\s*\d{1,2}\s*일)?)", _yp, s)
            for o in sorted(ph, key=len, reverse=True):
                s = s.replace(o, ph[o])
            for o, p in ph.items():
                s = s.replace(p, rep[o])
            s = re.sub(r"(제\s*)\d+(\s*\(당\)\s*기)", lambda m: f"{m.group(1)}{cn}{m.group(2)}", s)
            s = re.sub(r"(제\s*)\d+(\s*\(전\)\s*기)", lambda m: f"{m.group(1)}{pn}{m.group(2)}", s)
            np_ = getattr(self, "_name_pat", None)
            if np_ is not None:
                s = np_[0].sub(np_[1], s)
            ar = getattr(self, "_ann_report", None)
            if ar is not None:
                s = re.sub(r"\d{4}\s*년\s*\d{1,2}\s*월\s*\d{1,2}\s*일(?=의\s*감사보고서)", f"{ar.year}년 {ar.month}월 {ar.day}일", s)
            if prot:
                s = re.sub(r"\x02(\d+)\x02", lambda m: prot[int(m.group(1))], s)
            s = re.sub(rf"(제\s*){on_c}(\s*기)(?!\s*\()", lambda m: f"{m.group(1)}\x01{cn}{m.group(2)}", s)
            s = re.sub(rf"(제\s*){on_p}(\s*기)(?!\s*\()", lambda m: f"{m.group(1)}\x01{pn}{m.group(2)}", s)
            return s.replace("\x01", "")

        keep = {id(x) for e in self.root.iter() if e.attrib.get("_keep") for x in e.iter()}
        for e in self.root.iter():
            if id(e) in keep:
                e.attrib.pop("_keep", None)
                continue
            e.text, e.tail = sub(e.text), sub(e.tail)
            for a, v in list(e.attrib.items()):
                e.attrib[a] = sub(v)
            au = e.attrib.get("AUNIT", "")
            if au == "PERIODFROM2":
                e.attrib["AUNITVALUE"] = g["당기초"].strftime("%Y%m%d")
            elif au == "PERIODTO2":
                e.attrib["AUNITVALUE"] = g["당기말"].strftime("%Y%m%d")

    def _old_periods(self, s):
        D = r"(\d{4})년\s*(\d{2})월\s*(\d{2})일"
        G = r"[^제]{0,80}?"
        m = re.search(rf"제\s*(\d+)\s*기{G}{D}{G}부터{G}{D}{G}까지{G}제\s*(\d+)\s*기{G}{D}{G}부터{G}{D}{G}까지", s)
        if m:
            x = list(m.groups())
            d = lambda i: dt.date(int(x[i]), int(x[i + 1]), int(x[i + 2]))
            old = dict(cn=int(x[0]), cs=d(1), ce=d(4), pn=int(x[7]), ps=d(8), pe=d(11))
        else:
            m = re.search(rf"제\s*(\d+)\s*기{G}{D}{G}부터{G}{D}{G}까지", s)
            if not m:
                return None
            x = list(m.groups())
            d = lambda i: dt.date(int(x[i]), int(x[i + 1]), int(x[i + 2]))
            old = dict(cn=int(x[0]), cs=d(1), ce=d(4), pn=int(x[0]) - 1, ps=None, pe=None, first=True)
        ok = lambda q: old["ce"] < q <= old["ce"] + dt.timedelta(days=400)
        def near(words, span):
            hits = []
            for w in re.finditer(words, s):
                for a, b, c in re.findall(r"(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일", s[w.start():w.end() + span]):
                    q = dt.date(int(a), int(b), int(c))
                    if ok(q):
                        hits.append(q)
            return hits
        rep = near(r"회\s*계\s*법\s*인|대\s*표\s*이\s*사", 120)
        if rep:
            old["report"] = max(set(rep), key=rep.count)
        apr = [q for q in near(r"처분\s*(확정|예정)\s*일|확정\s*일|승인", 60) if q != old.get("report")]
        if apr:
            old["approval"] = max(set(apr), key=apr.count)
        return old

    def save(self, path):
        if self.annual is not None:
            pat = re.compile(r'\s*(&cr;)?\s*["“]?\s*(검토|감사)\s*받지\s*(않은|아니한)\s*재무제표\s*["”]?')
            n = 0
            for el in self.root.iter():
                for attr in ("text", "tail"):
                    v = getattr(el, attr)
                    if v and pat.search(v):
                        setattr(el, attr, pat.sub("", v))
                        n += 1
            if n:
                self.issues.append(f"[정리] 전기 칸 '검토받지 않은 재무제표' 표시 {n}곳 삭제(전년 같은 기간은 검토 받음)")
        save_dsd(self.entries, self.root, path)

def grid_row(tr):
    out, c = [], 0
    for cell in cells(tr):
        cs = int(cell.attrib.get("COLSPAN", "1") or 1)
        out.append((cell, c, c + cs - 1))
        c += cs
    return out

def _table_pairs(ta, tb):
    ""
    sig = lambda t: re.sub(r"[\d,().\s\-]", "", text(t))[:40]
    sa, sb = [sig(t) for t in ta], [sig(t) for t in tb]
    sm = difflib.SequenceMatcher(None, sa, sb, autojunk=False)
    out = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal" or (tag == "replace" and i2 - i1 == j2 - j1):
            out += [(i1 + k, j1 + k) for k in range(i2 - i1)]
    return out

def compare(gen_path, ans_path, align=False):
    ""
    _, a = load_dsd(gen_path)
    _, b = load_dsd(ans_path)
    ta, tb = list(a.iter("TABLE")), list(b.iter("TABLE"))
    res = []
    pairs = _table_pairs(ta, tb) if align else list(enumerate(range(min(len(ta), len(tb)))))
    for i, (x, y) in ((i, (ta[i], tb[j])) for i, j in pairs):
        rx = [[text(c) for c in cells(tr)] for tr in x.iter("TR")]
        ry = [[text(c) for c in cells(tr)] for tr in y.iter("TR")]
        tot = same = 0
        bad = []
        from collections import defaultdict
        ly = defaultdict(list)
        for r in ry:
            ly[re.sub(r"\s", "", r[0]) if r else ""].append(r)
        seen = defaultdict(int)
        for r in rx:
            key = re.sub(r"\s", "", r[0]) if r else ""
            n = seen[key]
            seen[key] += 1
            other = ly[key][n] if n < len(ly[key]) else None
            for k, v in enumerate(r):
                if parse_num(v) is None:
                    continue
                tot += 1
                w = other[k] if other and k < len(other) else None
                if w is not None and (parse_num(w) == parse_num(v)):
                    same += 1
                else:
                    bad.append((r[0][:20] if r else "", k, v, w))
        res.append((i, len(rx), len(ry), tot, same, bad[:4]))
    sa = re.sub(r"\s+", " ", " ".join(t for t in (text(p) for p in a.iter("P")) if t))
    sb = re.sub(r"\s+", " ", " ".join(t for t in (text(p) for p in b.iter("P")) if t))
    return res, len(ta), len(tb), difflib.SequenceMatcher(None, sa, sb).ratio()

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    a = sys.argv[1:]
    opt = lambda k: a[a.index(k) + 1] if k in a else None
    rd = dt.datetime.strptime(opt("--report-date"), "%Y-%m-%d").date() if opt("--report-date") else None
    G = Gen(a[0], a[1], rd, prior_bs=opt("--prior-bs"), sibling="--sibling" in a).run()
    G.save(a[2])
    print(f"생성: {a[2]}")
    print("  " + ", ".join(f"{k} {v}" for k, v in G.stats.items()))
    for x in G.issues[:60]:
        print("  " + x)
    if opt("--cmp"):
        res, na, nb, ratio = compare(a[2], opt("--cmp"))
        T = sum(r[3] for r in res)
        S = sum(r[4] for r in res)
        print(f"\n정답 대조: 표 {na}/{nb}, 숫자 칸 {S}/{T} 일치 ({S / max(T, 1):.1%}), 문단 글자 유사도 {ratio:.3f}")
        for i, n1, n2, tot, same, bad in res:
            if tot and same < tot or n1 != n2:
                print(f"  표{i:2d} 행 {n1}/{n2} 숫자 {same}/{tot}  {bad}")
