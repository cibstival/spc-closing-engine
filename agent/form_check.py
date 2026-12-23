""
import re
from decimal import Decimal

import gen_dsd as G

NUM = re.compile(r"^[\(\-]?\s*[\d,]+(\.\d+)?\s*\)?%?$")
ROMAN = "ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ"
HANGUL = "가나다라마바사아자차카타파하"

def _raw(cell):
    return "".join(cell.itertext())

def _is_num(s):
    s = s.strip()
    return bool(s) and bool(NUM.match(s)) and any(ch.isdigit() for ch in s)

def _year_like(s):
    return re.fullmatch(r"(19|20)\d\d", s) is not None

def _comma_ok(s):
    core = re.sub(r"[()\-%\s]", "", s)
    if "." in core:
        core = core.split(".")[0]
    if "," not in core:
        return len(core) < 4 or _year_like(core)
    return re.fullmatch(r"\d{1,3}(,\d{3})+", core) is not None

def check(path, label_only=False):
    _, root = G.load_dsd(path)
    out = []
    for ti, t in enumerate(root.iter("TABLE")):
        g = G.grid(t)
        seq = {"Ⅰ": [], "1": [], "가": []}
        for r, (tr, row) in enumerate(g):
            for c, a, b in row:
                raw = _raw(c)
                s = raw.strip()
                if not label_only and _is_num(s):
                    r2 = raw.strip("\r\n")
                    if r2 != r2.strip(" \xa0\t"):
                        out.append(("숫자 앞뒤 공백", ti, r, f"c{a} '{raw}'"))
                    if not _comma_ok(s):
                        out.append(("천 단위 쉼표", ti, r, f"c{a} '{s}'"))
            lab = G.text(row[0][0]).strip() if row else ""
            m = re.match(rf"^([{ROMAN}])\.", lab)
            if m:
                seq["Ⅰ"].append((r, ROMAN.index(m.group(1)) + 1))
                seq["1"], seq["가"] = [], []
                continue
            m = re.match(r"^(\d{1,2})\.", lab)
            if m:
                seq["1"].append((r, int(m.group(1))))
                seq["가"] = []
                if len(seq["1"]) >= 2 and seq["1"][-1][1] != seq["1"][-2][1] + 1 and seq["1"][-1][1] != 1:
                    out.append(("항목 번호 건너뜀", ti, r, f"'{lab[:20]}' 앞 번호 {seq['1'][-2][1]}"))
                continue
            m = re.match(rf"^([{HANGUL}])\.", lab)
            if m:
                seq["가"].append((r, HANGUL.index(m.group(1)) + 1))
                if len(seq["가"]) >= 2 and seq["가"][-1][1] != seq["가"][-2][1] + 1 and seq["가"][-1][1] != 1:
                    out.append(("항목 번호 건너뜀", ti, r, f"'{lab[:20]}' 앞 번호 {HANGUL[seq['가'][-2][1] - 1]}"))
        rs = [x for x in seq["Ⅰ"]]
        for (r0, n0), (r1, n1) in zip(rs, rs[1:]):
            if n1 != n0 + 1 and n1 != 1:
                out.append(("항목 번호 건너뜀", ti, r1, f"로마 숫자 {n0} 다음 {n1}"))
    for p in root.iter("P"):
        s = G.text(p)
        if re.search(r"XX\s*월|XX\s*일|○○|\?\?", s):
            out.append(("미완성 문구", -1, -1, s[:60]))
    return out

def fix(path):
    ""
    e, root = G.load_dsd(path)
    n = 0
    for t in root.iter("TABLE"):
        for tr, row in G.grid(t):
            for c, a, b in row:
                raw = _raw(c)
                s = raw.strip()
                if not _is_num(s):
                    continue
                r2 = raw.strip("\r\n")
                if r2 == r2.strip(" \xa0\t"):
                    continue
                new = s
                if G.set_cell(c, new):
                    n += 1
    if n:
        G.save_dsd(e, root, path)
    return n
