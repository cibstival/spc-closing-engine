
""
import os, re, json, copy, datetime as dt

HERE = os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
DIR = os.environ.get("SPC_SETTINGS_DIR") or os.path.join(STD, "셋팅")

DEFAULT = {
    "사업연도": {"종료월": [12]},
    "기수기준": None,
    "현금계정": 111,
    "순이익처리": {"방식": "없음"},
    "원천세": {"법인세율": 0.14, "지방세비율": 0.1, "소액부징수": 1000, "선급계정": [112, 134], "환급계정": 116,
             "기수초_미수금대체": True},
    "현금주의": False,
    "파생상품": None,
    "지급일안분": [],
    "계정매핑": [],
}
PLUG_DEFAULT = {
    "추가수수료": {"차변": 603, "대변": 211, "적요": "추가자산관리수수료", "결손먼저": True},
    "대손충당금": {"차변": 604, "대변": 122, "환입대변": 503, "적요": "대손충당금(순손익 0)", "결손먼저": True},
    "대손상각비": {"차변": 604, "대변": 139, "적요": "대손상각비(과세표준 0)"},
}

def _merge(a, b):
    out = copy.deepcopy(a)
    for k, v in (b or {}).items():
        out[k] = _merge(out[k], v) if isinstance(v, dict) and isinstance(out.get(k), dict) else v
    return out

def load(spc):
    f = os.path.join(DIR, f"{spc}.json")
    S = _merge(DEFAULT, json.load(open(f, encoding="utf-8")) if os.path.exists(f) else {})
    p = S["순이익처리"]
    S["순이익처리"] = _merge(PLUG_DEFAULT.get(p.get("방식"), {}), p)
    S["_file"] = f if os.path.exists(f) else None
    return S

def _d(v):
    return v if isinstance(v, dt.datetime) else dt.datetime.fromisoformat(v) if v else None

def _month_end(y, m):
    nx = dt.datetime(y + m // 12, m % 12 + 1, 1)
    return nx - dt.timedelta(days=1)

def fy_ends(S, a, b):
    ""
    ms = sorted(S["사업연도"]["종료월"])
    out, y = [], a.year - 1
    while True:
        for m in ms:
            e = _month_end(y, m)
            if e > b:
                return out
            if e >= a:
                out.append(e)
        y += 1

def period(S, cutoff):
    ""
    base = S.get("기수기준")
    if not base:
        raise ValueError("셋팅에 기수기준(셋팅한 기간의 기수·당기초·당기말)이 없음")
    k0, s0, e0 = base["기수"], _d(base["당기초"]), _d(base["당기말"])
    cutoff = _d(cutoff)
    e0 = fy_ends(S, e0, e0 + dt.timedelta(days=400))[0]
    F = fy_ends(S, cutoff, cutoff + dt.timedelta(days=400))[0]
    if cutoff < s0 and os.environ.get("SPC_PERIOD_BACK", "1") != "0":
        back = len(fy_ends(S, F, s0 - dt.timedelta(days=1)))
        kisu = k0 - back
        if kisu < 1:
            raise ValueError(f"기준일 {cutoff:%Y-%m-%d}이 셋팅 제{k0}기({s0:%Y-%m-%d}~)보다 {back}개 사업연도 앞 - 제1기 전")
        prev = fy_ends(S, F - dt.timedelta(days=800), F - dt.timedelta(days=1))
        cur_s = prev[-1] + dt.timedelta(days=1) if prev else None
        pre_e = cur_s - dt.timedelta(days=1) if cur_s and kisu > 1 else None
        pp = [e for e in prev if pre_e and e < pre_e]
        pre_s = pp[-1] + dt.timedelta(days=1) if pp and kisu > 2 else None
        if kisu == 1 and S.get("설립일") and _d(S["설립일"]) <= cutoff:
            return {"기수": 1, "전기초": None, "전기말": None, "당기초": _d(S["설립일"]), "당기말": cutoff}
        if cur_s is None or kisu == 1:
            raise ValueError(f"기준일 {cutoff:%Y-%m-%d}이 제1기 - 설립일을 셋팅에서 알 수 없음")
        return {"기수": kisu, "전기초": pre_s, "전기말": pre_e, "당기초": cur_s, "당기말": cutoff}
    n = len(fy_ends(S, e0 + dt.timedelta(days=1), F)) if cutoff > e0 else 0
    kisu = k0 + n
    ends = [e for e in fy_ends(S, s0, F) if e >= e0]
    cur_s = s0 if n == 0 else max(e for e in ends if e < F) + dt.timedelta(days=1)
    pre_e = cur_s - dt.timedelta(days=1) if n > 0 else None
    pre_s = (s0 if n == 1 else max(e for e in ends if e < pre_e) + dt.timedelta(days=1)) if pre_e else None
    return {"기수": kisu, "전기초": pre_s, "전기말": pre_e, "당기초": cur_s, "당기말": cutoff}

def match_account(S, item, kind, io):
    ""
    for m in S.get("계정매핑") or []:
        if re.search(m["항목"], str(item or "")) and m.get("금액구분", kind) == kind and m.get("유출입", io) == io:
            return m["계정"]
    return None
